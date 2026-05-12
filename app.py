from __future__ import annotations

import io
import re
from difflib import SequenceMatcher
from collections import OrderedDict
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Set, Tuple, Union

import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ============================================================
# Константы приложения
# ============================================================

APP_TITLE = "Генератор динамики ОКПО по МО"

# Локальные файлы по умолчанию. Если они лежат рядом с app.py,
# приложение автоматически подхватит их без ручной загрузки.
LOCAL_MO_PATH = "МО.xlsx"
LOCAL_OKTMO3_PATH = "октмо3.xlsx"
LOCAL_DOC_PATH = "Основной документ.docx"
LOCAL_COMPARISON_DIRS = OrderedDict(
    [
        ("Водопровод", "flash/1-водопровод"),
        ("Канализация", "flash/1-канализация"),
        ("КХ", "flash/1-КХ"),
        ("ТЕП", "flash/1-ТЕП"),
    ]
)
COMPARISON_FILE_SUFFIXES = {".xlsx", ".xlsm", ".xls"}
OKPO_WIDTH = 8

# Оформление Excel.
HEADER_FILL = PatternFill("solid", fgColor="D9EAF7")
SUBHEADER_FILL = PatternFill("solid", fgColor="EEF5FB")
BASE_YEAR_FILL = PatternFill("solid", fgColor="DDEBF7")
REPORT_YEAR_FILL = PatternFill("solid", fgColor="E2F0D9")
DIFF_HEADER_FILL = PatternFill("solid", fgColor="FFF2CC")
PROVENANCE_FILL = PatternFill("solid", fgColor="F3F7FB")
TOTAL_FILL = PatternFill("solid", fgColor="FFF2CC")
CONTROL_FILL = PatternFill("solid", fgColor="FCE4D6")
SUMMARY_FILL = PatternFill("solid", fgColor="F7F7F7")
NOTE_FILL = PatternFill("solid", fgColor="F3F7FB")
COMPARISON_HEADER_FILL = PatternFill("solid", fgColor="E8F1FB")
COMPARISON_SUBHEADER_FILL = PatternFill("solid", fgColor="F4F8FC")
COMPARISON_DATA_FILL = PatternFill("solid", fgColor="FAFCFE")
POSITIVE_FILL = PatternFill("solid", fgColor="E2F0D9")
NEGATIVE_FILL = PatternFill("solid", fgColor="FCE4D6")
MUTED_FILL = PatternFill("solid", fgColor="F2F2F2")
INACTIVE_SUMMARY_FILL = PatternFill("solid", fgColor="E7E6E6")
SEPARATOR_FILL = PatternFill("solid", fgColor="FFFFFF")
GROUP_HEADER_FILLS = [
    PatternFill("solid", fgColor="D9EAF7"),
    PatternFill("solid", fgColor="E2F0D9"),
    PatternFill("solid", fgColor="FCE4D6"),
    PatternFill("solid", fgColor="FFF2CC"),
    PatternFill("solid", fgColor="EDE7F6"),
    PatternFill("solid", fgColor="DDEBF7"),
]
GROUP_SUBHEADER_FILLS = [
    PatternFill("solid", fgColor="EEF5FB"),
    PatternFill("solid", fgColor="F0F7EC"),
    PatternFill("solid", fgColor="FDF0E8"),
    PatternFill("solid", fgColor="FFF8DD"),
    PatternFill("solid", fgColor="F3EFFB"),
    PatternFill("solid", fgColor="EDF5FC"),
]

THIN_SIDE = Side(style="thin", color="808080")
THICK_SIDE = Side(style="thick", color="9E9E9E")
ALL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
SEPARATOR_BORDER = Border(left=THICK_SIDE, right=THICK_SIDE)

MISSING_MARKER = "х"
EXCEL_INTEGER_FORMAT = "0"
EXCEL_DECIMAL_FORMAT = "0.####"


# ============================================================
# Конфигурация разделов
# ============================================================

OFFICIAL_MO_TYPE_CODES = ["15", "20"]
OFFICIAL_MO_TYPE_NAMES = {
    "15": "Городской округ",
    "20": "Муниципальный округ",
}

SECTION_1_TOTAL_RAW = "1112100010036_059_1"
SECTION_1_DETAIL_RAW = "1112100010036_059_2"
SECTION_1_LEGEND_TEXT = (
    "х — строка не относится к конкретному населённому пункту; "
    "в итоговых и контрольных строках код ОКТМО населённого пункта не заполняется"
)

# Раздел 1. Территория
SECTION_1_METRICS = [
    {
        "title": "Общая площадь земель муниципального образования, га",
        "indicator": "1112100010036_059",
    }
]

# Раздел 2. Объекты бытового обслуживания
SECTION_2_METRICS = [
    {
        "title": "Число объектов бытового обслуживания населения, оказывающих услуги, ед",
        "header_title": "Всего объектов бытового обслуживания",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "95.96.45.001.АГ",
    },
    {
        "title": "по ремонту, окраске и пошиву обуви, ед",
        "header_title": "Ремонт и пошив обуви",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "95.23.10.001.АГ",
    },
    {
        "title": "по ремонту и пошиву швейных, меховых и кожаных изделий, головных уборов и изделий текстильной галантереи, ремонту, пошиву и вязанию трикотажных изделий, ед",
        "header_title": "Ремонт и пошив одежды/кожи/трикотажа",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "95.29.11.001.АГ",
    },
    {
        "title": "по ремонту и техническому обслуживанию бытовой радиоэлектронной аппаратуры, бытовых машин и приборов и изготовлению металлоизделий, ед",
        "header_title": "Ремонт бытовой техники и металлоизделий",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "95.22.10.001.АГ",
    },
    {
        "title": "по техническому обслуживанию и ремонту транспортных средств, машин и оборудования, ед",
        "header_title": "Ремонт и ТО транспорта",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "45.20.11.001.АГ",
    },
    {
        "title": "по изготовлению и ремонту мебели, ед",
        "header_title": "Изготовление и ремонт мебели",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "95.24.10.001.АГ",
    },
    {
        "title": "химической чистки и крашения, услуги прачечных, ед",
        "header_title": "Химчистка и прачечные",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "96.01.12.001.АГ",
    },
    {
        "title": "по ремонту и строительству жилья и других построек, ед",
        "header_title": "Ремонт и строительство жилья",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "43.22.11.001.АГ",
    },
    {
        "title": "бань и душевых, ед",
        "header_title": "Бани и душевые",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "96.04.10.001.АГ",
    },
    {
        "title": "парикмахерских, ед",
        "header_title": "Парикмахерские",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "96.02.13.001.АГ",
    },
    {
        "title": "фотоателье, ед",
        "header_title": "Фотоателье",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "74.20.21.001.АГ",
    },
    {
        "title": "ритуальные, ед",
        "header_title": "Ритуальные услуги",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "96.03.11.001.АГ",
    },
    {
        "title": "прочие виды бытовых услуг, ед",
        "header_title": "Прочие бытовые услуги",
        "indicator": "1351000010054_642",
        "dim_field": "okpd2",
        "dim_value": "96.09.19.001.АГ",
    },
    {
        "title": "Число приемных пунктов бытового обслуживания, принимающих заказы от населения на оказание услуг, ед",
        "header_title": "Всего приемных пунктов",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "95.96.74.001.АГ",
    },
    {
        "title": "по ремонту, окраске и пошиву обуви, ед",
        "header_title": "Приемные пункты: обувь",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "95.23.10.001.АГ",
    },
    {
        "title": "по ремонту и пошиву швейных, меховых и кожаных изделий, головных уборов и изделий текстильной галантереи, ремонту, пошиву и вязанию трикотажных изделий, ед",
        "header_title": "Приемные пункты: одежда/кожа/трикотаж",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "95.29.11.001.АГ",
    },
    {
        "title": "по ремонту и техническому обслуживанию бытовой радиоэлектронной аппаратуры, бытовых машин и приборов и изготовлению металлоизделий, ед",
        "header_title": "Приемные пункты: бытовая техника",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "95.22.10.001.АГ",
    },
    {
        "title": "по изготовлению и ремонту мебели, ед",
        "header_title": "Приемные пункты: мебель",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "95.24.10.001.АГ",
    },
    {
        "title": "химической чистки и крашения, услуги прачечных, ед",
        "header_title": "Приемные пункты: химчистка",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "96.01.12.001.АГ",
    },
    {
        "title": "по ремонту и строительству жилья и других построек, ед",
        "header_title": "Приемные пункты: ремонт/строительство жилья",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "43.22.11.001.АГ",
    },
    {
        "title": "фотоателье, ед",
        "header_title": "Приемные пункты: фотоателье",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "74.20.21.001.АГ",
    },
    {
        "title": "ритуальных, ед",
        "header_title": "Приемные пункты: ритуальные",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "96.03.11.001.АГ",
    },
    {
        "title": "прочих видов бытовых услуг, ед",
        "header_title": "Приемные пункты: прочие услуги",
        "indicator": "1351000010056_642",
        "dim_field": "okpd2",
        "dim_value": "96.09.19.001.АГ",
    },
]

SECTION_2_INDICATOR_CODES = sorted({metric["indicator"] for metric in SECTION_2_METRICS})
SECTION_2_INDICATOR_SET = set(SECTION_2_INDICATOR_CODES)
SECTION_2_RAW_TOTAL_CODES = {f"{indicator}_1" for indicator in SECTION_2_INDICATOR_CODES}
SECTION_2_RAW_DETAIL_CODES = {f"{indicator}_2" for indicator in SECTION_2_INDICATOR_CODES}
SECTION_2_GROUP_BREAK_AFTER = [1, 13, 14]
SECTION_2_LEGEND_TEXT = "х — детализация по населённым пунктам в ПБД отсутствует (данные только на уровне МО)"
SECTION_1_FORBIDDEN_DIM_FIELDS = ["okpd2", "sport", "water_type", "mostep", "kanal", "social_org_type"]
SECTION_2_FORBIDDEN_DIM_FIELDS = ["sport", "water_type", "mostep", "kanal", "social_org_type"]
SECTION_2_ALLOWED_OKPD2 = {
    indicator: {metric["dim_value"] for metric in SECTION_2_METRICS if metric["indicator"] == indicator}
    for indicator in SECTION_2_INDICATOR_CODES
}

# Раздел 3. Спортивные сооружения
SECTION_3_METRICS = [
    {
        "title": "Число спортивных сооружений – всего, ед",
        "header_title": "Всего сооружений",
        "indicator": "2263000010001_642",
        "dim_field": "sport",
        "dim_value": "600",
    },
    {
        "title": "из них муниципальные, ед",
        "header_title": "Муниципальные",
        "indicator": "2263000010008_642",
        "dim_field": "sport",
        "dim_value": "600",
    },
    {
        "title": "стадионы с трибунами, ед",
        "header_title": "Стадионы",
        "indicator": "2263000010001_642",
        "dim_field": "sport",
        "dim_value": "602",
    },
    {
        "title": "из них муниципальные стадионы, ед",
        "header_title": "Муниципальные стадионы",
        "indicator": "2263000010008_642",
        "dim_field": "sport",
        "dim_value": "602",
    },
    {
        "title": "плоскостные спортивные сооружения, ед",
        "header_title": "Плоскостные",
        "indicator": "2263000010001_642",
        "dim_field": "sport",
        "dim_value": "603",
    },
    {
        "title": "из них муниципальные плоскостные сооружения, ед",
        "header_title": "Муниципальные плоскостные",
        "indicator": "2263000010008_642",
        "dim_field": "sport",
        "dim_value": "603",
    },
    {
        "title": "спортивные залы, ед",
        "header_title": "Спортзалы",
        "indicator": "2263000010001_642",
        "dim_field": "sport",
        "dim_value": "621",
    },
    {
        "title": "из них муниципальные спортивные залы, ед",
        "header_title": "Муниципальные спортзалы",
        "indicator": "2263000010008_642",
        "dim_field": "sport",
        "dim_value": "621",
    },
    {
        "title": "плавательные бассейны, ед",
        "header_title": "Бассейны",
        "indicator": "2263000010001_642",
        "dim_field": "sport",
        "dim_value": "629",
    },
    {
        "title": "из них муниципальные бассейны, ед",
        "header_title": "Муниципальные бассейны",
        "indicator": "2263000010008_642",
        "dim_field": "sport",
        "dim_value": "629",
    },
    {
        "title": "Число детско-юношеских спортивных школ, ед",
        "header_title": "ДЮСШ",
        "indicator": "2263000010009_642",
        "dim_field": "social_org_type",
        "dim_value": "5.4.04",
    },
    {
        "title": "из них самостоятельные спортивные школы, ед",
        "header_title": "Самостоятельные спортшколы",
        "indicator": "2263000010009_642",
        "dim_field": "social_org_type",
        "dim_value": "5.4.05",
    },
    {
        "title": "Численность занимающихся в детско-юношеских спортивных школах, чел",
        "header_title": "Занимающиеся",
        "indicator": "2263000010006_792",
    },
]

SECTION_3_INDICATOR_CODES = sorted({metric["indicator"] for metric in SECTION_3_METRICS})
SECTION_3_INDICATOR_SET = set(SECTION_3_INDICATOR_CODES)
SECTION_3_RAW_TOTAL_CODES = {f"{indicator}_1" for indicator in SECTION_3_INDICATOR_CODES}
SECTION_3_RAW_DETAIL_CODES = {f"{indicator}_2" for indicator in SECTION_3_INDICATOR_CODES}
SECTION_3_SPORT_INDICATOR_CODES = {"2263000010001_642", "2263000010008_642"}
SECTION_3_SOCIAL_INDICATOR_CODES = {"2263000010009_642"}
SECTION_3_NO_DIM_INDICATOR_CODES = {"2263000010006_792"}
SECTION_3_ALLOWED_SPORT_VALUES = {
    str(metric["dim_value"])
    for metric in SECTION_3_METRICS
    if metric.get("dim_field") == "sport"
}
SECTION_3_ALLOWED_SOCIAL_VALUES = {
    str(metric["dim_value"])
    for metric in SECTION_3_METRICS
    if metric.get("dim_field") == "social_org_type"
}
SECTION_3_FORBIDDEN_DIM_FIELDS = ["okpd2", "water_type", "mostep", "kanal"]
SECTION_3_GROUP_BREAK_AFTER = [2, 4, 6, 8, 10]
SECTION_3_LEGEND_TEXT = "х — детализация по населённым пунктам в ПБД отсутствует (данные только на уровне МО)"

for idx, metric in enumerate(SECTION_2_METRICS, start=1):
    metric["group"] = "objects" if idx <= 13 else "pickup"

SECTION_3_GROUP_SPECS = [
    ("all", 0, 2),
    ("stadiums", 2, 4),
    ("grounds", 4, 6),
    ("halls", 6, 8),
    ("pools", 8, 10),
    ("schools", 10, len(SECTION_3_METRICS)),
]
for group_name, start_idx, end_idx in SECTION_3_GROUP_SPECS:
    for metric in SECTION_3_METRICS[start_idx:end_idx]:
        metric["group"] = group_name

# Раздел 4. Коммунальная сфера
SECTION_4_METRICS = [
    {
        "title": "Общая протяженность улиц, проездов, набережных, км",
        "indicator": "2232100010005_008",
    },
    {
        "title": "Общая протяженность освещенных частей улиц, проездов, набережных, км",
        "indicator": "2232100010006_008",
    },
    {
        "title": "Вывезено за год твердых коммунальных отходов, тыс. м3",
        "indicator": "2136000010006_114",
    },
    {
        "title": "Вывезено за год твердых коммунальных отходов, тыс. т",
        "indicator": "2136000010006_169",
    },
    {
        "title": "Из них на объекты обработки отходов, тыс. м3",
        "indicator": "2136000010009_114",
    },
    {
        "title": "Из них на объекты обработки отходов, тыс. т",
        "indicator": "2136000010009_169",
    },
    {
        "title": "Одиночное протяжение уличной газовой сети, м",
        "indicator": "1111115010009_006",
    },
    {
        "title": "Количество негазифицированных населенных пунктов, ед",
        "indicator": "2232200010016_642",
    },
    {
        "title": "Число источников теплоснабжения, ед",
        "indicator": "2232200010014_642",
        "dim_field": "mostep",
        "dim_value": "1",
    },
    {
        "title": "Из них мощностью до 3 Гкал/ч, ед",
        "indicator": "2232200010014_642",
        "dim_field": "mostep",
        "dim_value": "2",
    },
    {
        "title": "Протяженность тепловых и паровых сетей, м",
        "indicator": "1111115010007_006",
    },
    {
        "title": "В том числе нуждающихся в замене, м",
        "indicator": "1111115010008_006",
    },
    {
        "title": "Тепловые и паровые сети, замененные и отремонтированные за год, м",
        "indicator": "1111115010097_006",
    },
    {
        "title": "Одиночное протяжение уличной водопроводной сети, м",
        "indicator": "1111115010111_006",
        "dim_field": "water_type",
        "dim_value": "1",
    },
    {
        "title": "В том числе нуждающейся в замене водопроводной сети, м",
        "indicator": "1111115010111_006",
        "dim_field": "water_type",
        "dim_value": "2",
    },
    {
        "title": "Водопроводная сеть, замененная и отремонтированная за год, м",
        "indicator": "1111115010098_006",
    },
    {
        "title": "Количество населенных пунктов без водопровода, ед",
        "indicator": "2136000010059_642",
    },
    {
        "title": "Одиночное протяжение уличной канализационной сети, м",
        "indicator": "1111115010006_006",
        "dim_field": "kanal",
        "dim_value": "4",
    },
    {
        "title": "В том числе нуждающейся в замене канализационной сети, м",
        "indicator": "1111115010006_006",
        "dim_field": "kanal",
        "dim_value": "5",
    },
    {
        "title": "Канализационная сеть, замененная и отремонтированная за год, м",
        "indicator": "1111115010099_006",
    },
    {
        "title": "Количество населенных пунктов без канализации, ед",
        "indicator": "2136000010060_642",
    },
]
SECTION_4_INDICATOR_CODES = sorted({metric["indicator"] for metric in SECTION_4_METRICS})
SECTION_4_INDICATOR_SET = set(SECTION_4_INDICATOR_CODES)
SECTION_4_RAW_TOTAL_CODES = {f"{indicator}_1" for indicator in SECTION_4_INDICATOR_CODES}
SECTION_4_RAW_DETAIL_CODES = {f"{indicator}_2" for indicator in SECTION_4_INDICATOR_CODES}
SECTION_4_LEGEND_TEXT = "х — данные за соответствующий год/уровень отсутствуют либо детализация по населённым пунктам в ПБД отсутствует"
SECTION_4_FORBIDDEN_DIM_FIELDS = ["okpd2", "sport", "social_org_type"]
SECTION_4_MOSTEP_INDICATOR_CODES = {"2232200010014_642"}
SECTION_4_WATER_INDICATOR_CODES = {"1111115010111_006"}
SECTION_4_KANAL_INDICATOR_CODES = {"1111115010006_006"}
SECTION_4_ALLOWED_MOSTEP_VALUES = {
    str(metric["dim_value"])
    for metric in SECTION_4_METRICS
    if metric.get("dim_field") == "mostep"
}
SECTION_4_ALLOWED_WATER_VALUES = {
    str(metric["dim_value"])
    for metric in SECTION_4_METRICS
    if metric.get("dim_field") == "water_type"
}
SECTION_4_ALLOWED_KANAL_VALUES = {
    str(metric["dim_value"])
    for metric in SECTION_4_METRICS
    if metric.get("dim_field") == "kanal"
}
SECTION_4_GROUP_BREAK_AFTER = [2, 6, 8, 13, 17]

SECTION_4_GROUP_SPECS = [
    ("streets", 0, 2),
    ("waste", 2, 6),
    ("gas", 6, 8),
    ("heat", 8, 13),
    ("water", 13, 17),
    ("sewer", 17, len(SECTION_4_METRICS)),
]
for group_name, start_idx, end_idx in SECTION_4_GROUP_SPECS:
    for metric in SECTION_4_METRICS[start_idx:end_idx]:
        metric["group"] = group_name

# Раздел 5. Здравоохранение
SECTION_5_METRICS = [
    {
        "title": "Число лечебно-профилактических организаций, ед",
        "indicator": "2241100010001_642",
    }
]
SECTION_5_INDICATOR_CODES = sorted({metric["indicator"] for metric in SECTION_5_METRICS})
SECTION_5_INDICATOR_SET = set(SECTION_5_INDICATOR_CODES)
SECTION_5_RAW_TOTAL_CODES = {f"{indicator}_1" for indicator in SECTION_5_INDICATOR_CODES}
SECTION_5_RAW_DETAIL_CODES = {f"{indicator}_2" for indicator in SECTION_5_INDICATOR_CODES}
SECTION_5_FORBIDDEN_DIM_FIELDS = ["okpd2", "sport", "water_type", "mostep", "kanal", "social_org_type"]
SECTION_5_LEGEND_TEXT = "х — данные за соответствующий год/уровень отсутствуют либо детализация по населённым пунктам в ПБД отсутствует"

# Раздел 6. Почтовая и телефонная связь
SECTION_6_METRICS = [
    {
        "title": "Число сельских населенных пунктов, обслуживаемых почтовой связью, ед",
        "indicator": "2232100010034_642",
    },
    {
        "title": "Число телефонизированных сельских населенных пунктов, ед",
        "indicator": "2232100010035_642",
    },
]
SECTION_6_INDICATOR_CODES = sorted({metric["indicator"] for metric in SECTION_6_METRICS})
SECTION_6_INDICATOR_SET = set(SECTION_6_INDICATOR_CODES)
SECTION_6_RAW_TOTAL_CODES = {f"{indicator}_1" for indicator in SECTION_6_INDICATOR_CODES}
SECTION_6_RAW_DETAIL_CODES = {f"{indicator}_2" for indicator in SECTION_6_INDICATOR_CODES}
SECTION_6_FORBIDDEN_DIM_FIELDS = ["okpd2", "sport", "water_type", "mostep", "kanal", "social_org_type"]
SECTION_6_LEGEND_TEXT = "х — данные за соответствующий год/уровень отсутствуют либо детализация по населённым пунктам в ПБД отсутствует"

COMPARISON_TABLE_SPECS = [
    {
        "id": "kh_streets",
        "section_no": 4,
        "type_label": "КХ",
        "match_any": ["протяженность улиц"],
        "columns": [
            {
                "label": "КХ: улицы",
                "metric_ref": ("2232100010005_008", None, None),
                "header_all": ["общая протяженность улиц"],
                "header_exclude": ["освещенных"],
                "multiplier": 1.0,
            },
            {
                "label": "КХ: освещенные",
                "metric_ref": ("2232100010006_008", None, None),
                "header_all": ["освещенных частей улиц"],
                "multiplier": 1.0,
            },
        ],
    },
    {
        "id": "tep_sources",
        "section_no": 4,
        "type_label": "Теплоснабжение",
        "match_any": ["число источников теплоснабжения"],
        "columns": [
            {
                "label": "Теплоснабжение: всего",
                "metric_ref": ("2232200010014_642", "mostep", "1"),
                "header_all": ["число источников теплоснабжения", "всего"],
                "header_exclude": ["до 3"],
                "multiplier": 1.0,
            },
            {
                "label": "Теплоснабжение: до 3 Гкал/ч",
                "metric_ref": ("2232200010014_642", "mostep", "2"),
                "header_any": ["до 3 гигакал", "до 3 гкал"],
                "multiplier": 1.0,
            },
        ],
    },
    {
        "id": "tep_length",
        "section_no": 4,
        "type_label": "Тепловые сети",
        "match_any": ["протяженность тепловых и паровых сетей"],
        "columns": [
            {
                "label": "Теплосети: протяженность",
                "metric_ref": ("1111115010007_006", None, None),
                "header_all": ["протяженность тепловых и паровых сетей"],
                "header_exclude": ["нуждающихся в замене"],
                "multiplier": 1000.0,
            },
            {
                "label": "Теплосети: нуждаются в замене",
                "metric_ref": ("1111115010008_006", None, None),
                "header_all": ["нуждающихся в замене"],
                "multiplier": 1000.0,
            },
        ],
    },
    {
        "id": "tep_replaced",
        "section_no": 4,
        "type_label": "Тепловые сети",
        "match_any": ["замена тепловых сетей", "заменено тепловых"],
        "columns": [
            {
                "label": "Теплосети: заменено",
                "metric_ref": ("1111115010097_006", None, None),
                "header_any": ["заменено тепловых", "всего"],
                "multiplier": 1000.0,
            },
        ],
    },
    {
        "id": "water_length",
        "section_no": 4,
        "type_label": "Водопровод",
        "match_any": ["водопроводных сетей"],
        "match_all": ["нуждающ"],
        "columns": [
            {
                "label": "Водопровод: протяженность",
                "metric_ref": ("1111115010111_006", "water_type", "1"),
                "header_all": ["уличной водопроводной сети"],
                "header_exclude": ["нуждающейся", "гр.17"],
                "multiplier": 1000.0,
            },
            {
                "label": "Водопровод: нуждается в замене",
                "metric_ref": ("1111115010111_006", "water_type", "2"),
                "header_any": ["гр.17", "нуждающейся в замене"],
                "multiplier": 1000.0,
            },
        ],
    },
    {
        "id": "water_replaced",
        "section_no": 4,
        "type_label": "Водопровод",
        "match_any": ["заменено водопроводных сетей"],
        "columns": [
            {
                "label": "Водопровод: заменено",
                "metric_ref": ("1111115010098_006", None, None),
                "header_any": ["гр.18", "уличной водопроводной сети"],
                "multiplier": 1000.0,
            },
        ],
    },
    {
        "id": "kanal_length",
        "section_no": 4,
        "type_label": "Канализация",
        "match_any": ["канализационных сетей"],
        "match_all": ["на конец года"],
        "match_exclude": ["заменено канализационных сетей", "экономия от работ по модернизации"],
        "columns": [
            {
                "label": "Канализация: протяженность",
                "metric_ref": ("1111115010006_006", "kanal", "4"),
                "header_all": ["уличной канализационной сети"],
                "multiplier": 1000.0,
            },
            {
                "label": "Канализация: нуждается в замене",
                "metric_ref": ("1111115010006_006", "kanal", "5"),
                "header_any": ["уличной канализационной сети, нуждающейся", "нуждающихся в замене"],
                "multiplier": 1000.0,
            },
        ],
    },
    {
        "id": "kanal_replaced",
        "section_no": 4,
        "type_label": "Канализация",
        "match_any": ["заменено канализационных сетей"],
        "columns": [
            {
                "label": "Канализация: заменено",
                "metric_ref": ("1111115010099_006", None, None),
                "header_all": ["уличной канализационной сети"],
                "multiplier": 1000.0,
            },
        ],
    },
]

SECTION_METRICS_BY_NO = {
    1: SECTION_1_METRICS,
    2: SECTION_2_METRICS,
    3: SECTION_3_METRICS,
    4: SECTION_4_METRICS,
    5: SECTION_5_METRICS,
    6: SECTION_6_METRICS,
}

SECTION_LAYOUT_OPTIONS = {
    1: {"show_meta_note": False, "include_detail_rows": True, "include_settlement_control": True, "detail_mode": "auto"},
    2: {"include_detail_rows": True, "include_settlement_control": True, "detail_mode": "auto"},
    3: {"include_detail_rows": True, "include_settlement_control": True, "detail_mode": "auto"},
    4: {"include_detail_rows": True, "include_settlement_control": True, "detail_mode": "auto"},
    5: {"include_detail_rows": True, "include_settlement_control": True, "detail_mode": "auto"},
    6: {"include_detail_rows": True, "include_settlement_control": True, "detail_mode": "auto"},
}

# ============================================================
# Вспомогательные структуры данных
# ============================================================

@dataclass
class ReferenceFileState:
    name: str
    bytes_data: Optional[bytes]
    source_label: str


@dataclass
class ComparisonValueColumn:
    id: str
    section_no: int
    metric_key: str
    subheader: str
    source_header: str
    metric_label: str
    source_type: str
    year: Optional[int]
    file_name: str
    row_values: List[Tuple[str, Optional[float]]]
    scope: str = ""
    row_captions: Optional[List[Tuple[str, str]]] = None


@dataclass
class ComparisonUploadParse:
    file_name: str
    year: Optional[int]
    source_type: str
    columns: List[ComparisonValueColumn]
    comment: str


@dataclass
class SettlementItem:
    name: str
    oktmo: str
    seq: int


@dataclass
class Section1Reconciliation:
    detail_rows: List[dict]
    unmatched_rows: List[dict]
    reference_only_rows: List[dict]
    matched_total: Dict[str, object]
    unmatched_total: Optional[Dict[str, object]]
    detail_present: bool
    matched_count: int
    unmatched_count: int
    reference_only_count: int


# ============================================================
# Общие утилиты
# ============================================================

def normalize_text(value: object) -> str:
    """Нормализация текста для поиска и сравнения значений."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    text = str(value).replace("\xa0", " ")
    text = re.sub(r"\s+", " ", text).strip()
    return text


def clean_code(value: object, width: Optional[int] = None) -> str:
    """Нормализация кодов ОКПО/ОКТМО/разрезов."""
    text = normalize_text(value)
    text = re.sub(r"\.0$", "", text)
    text = re.sub(r"[^0-9A-Za-zА-Яа-яЁё.\-_]", "", text)
    if width and text.isdigit():
        return text.zfill(width)
    return text


def value_is_present(value: object) -> bool:
    """Есть ли у значения реальное числовое/текстовое наполнение, а не NaN/None."""
    if value is None:
        return False
    try:
        return not pd.isna(value)
    except Exception:
        return True


def normalize_number(value: object) -> float:
    """Нормализация числа для выгрузки в Excel с зачисткой -0.0."""
    number = round(float(value), 4)
    return 0.0 if abs(number) < 1e-9 else number


def is_effective_integer(value: object) -> bool:
    """Проверка, что числовое значение фактически целое и не должно иметь десятичный разделитель."""
    if not isinstance(value, (int, float)):
        return False
    return abs(float(value) - round(float(value))) < 1e-9


def excel_number_format_for_value(value: object) -> str:
    """Подбор Excel-формата без хвостовой запятой у целых значений."""
    return EXCEL_INTEGER_FORMAT if is_effective_integer(value) else EXCEL_DECIMAL_FORMAT


def render_value(value: object, exists: bool, missing_marker: str = MISSING_MARKER) -> object:
    """Единая методологическая отрисовка значения без искусственных нулей."""
    if not exists or not value_is_present(value):
        return missing_marker
    return normalize_number(value)


def render_diff(
    base_value: object,
    report_value: object,
    base_exists: bool,
    report_exists: bool,
    missing_marker: str = MISSING_MARKER,
) -> object:
    """Отклонение считается только если обе стороны реально существуют."""
    if not base_exists or not report_exists:
        return missing_marker
    if not value_is_present(base_value) or not value_is_present(report_value):
        return missing_marker
    return normalize_number(float(report_value) - float(base_value))


def grouped_sum_preserve_missing(df: pd.DataFrame, keys: Union[str, List[str]]) -> pd.DataFrame:
    """Суммирование с сохранением отсутствия значения: all-NaN не превращается в искусственный 0."""
    group_keys = [keys] if isinstance(keys, str) else list(keys)
    grouped = df.groupby(group_keys, dropna=False)["value"].sum(min_count=1).reset_index()
    return grouped[grouped["value"].map(value_is_present)].copy()


def safe_float(value: object) -> float:
    """Безопасное преобразование значения в float."""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    text = str(value).replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except Exception:
        return 0.0


def auto_width(ws, widths: Dict[int, float]) -> None:
    """Установка ширины столбцов."""
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def readable_mo_sheet_prefix(mo_name: str) -> str:
    """Короткое и понятное имя МО для названия листа."""
    text = normalize_text(mo_name)
    for junk in [
        "АДМИНИСТРАЦИЯ ",
        "МУНИЦИПАЛЬНОГО ",
        "ГОРОДСКОГО ",
        "ОКРУГА ",
        "ГОРОДА ",
    ]:
        text = text.replace(junk, "")
    text = re.sub(r"\s+", " ", text).strip(" -—")
    return text or normalize_text(mo_name)


def make_section_sheet_name(mo_name: str, section_no: int) -> str:
    """Формирование понятного имени листа при нескольких МО."""
    prefix = readable_mo_sheet_prefix(mo_name)
    candidate = f"{prefix} — Раздел {section_no}"
    return candidate[:31]


def metric_display_title(metric: dict) -> str:
    """Человекочитаемый заголовок метрики с обязательным кодом показателя."""
    title = metric["title"]
    if metric.get("dim_field") and metric.get("dim_value"):
        title += f" [{metric['dim_field']}={metric['dim_value']}]"
    title += f" ({metric['indicator']})"
    return title


def metric_header_comment(metric: dict) -> str:
    """Подсказка для сокращённого заголовка в шапке Excel."""
    lines = [
        f"Полное наименование: {normalize_text(metric['title'])}",
        f"Код показателя: {metric['indicator']}",
    ]
    if metric.get("dim_field") and metric.get("dim_value"):
        lines.append(f"Разрез: {metric['dim_field']}={metric['dim_value']}")
    return "\n".join(lines)


def metric_header_title(metric: dict) -> str:
    """Короткий заголовок метрики для шапки Excel."""
    return normalize_text(metric.get("header_title") or metric["title"])


def normalize_group_breaks(group_break_after: Optional[Union[int, Iterable[int]]]) -> Set[int]:
    """Нормализация списка мест разрыва между логическими блоками показателей."""
    if group_break_after is None:
        return set()
    if isinstance(group_break_after, int):
        return {group_break_after}
    return {int(item) for item in group_break_after}


def metric_ref_key(indicator: str, dim_field: Optional[str] = None, dim_value: Optional[str] = None) -> str:
    """Единый ключ метрики для привязки дополнительных сравнительных столбцов."""
    return "|".join([
        normalize_text(indicator),
        normalize_text(dim_field),
        clean_code(dim_value),
    ])


def metric_to_ref_key(metric: dict) -> str:
    """Ключ метрики из её словаря-конфигурации."""
    return metric_ref_key(metric["indicator"], metric.get("dim_field"), metric.get("dim_value"))


def section_total_columns(
    metrics: List[dict],
    *,
    group_break_after: Optional[Union[int, Iterable[int]]] = None,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> int:
    """Полная ширина таблицы раздела в столбцах Excel."""
    total = 4
    comparison_columns_by_metric = comparison_columns_by_metric or {}
    for metric in metrics:
        total += 3 + len(comparison_columns_by_metric.get(metric_to_ref_key(metric), []))
    breaks = {idx for idx in normalize_group_breaks(group_break_after) if 0 < idx < len(metrics)}
    total += len(breaks)
    return total


def style_cell(cell, *, bold: bool = False, fill=None, center: bool = False) -> None:
    """Базовый стиль ячейки."""
    cell.font = Font(name="Calibri", size=11, bold=bold)
    cell.border = ALL_BORDER
    cell.alignment = Alignment(
        horizontal="center" if center else "left",
        vertical="center",
        wrap_text=True,
    )
    if fill is not None:
        cell.fill = fill


def style_diff_value_cell(cell, value: object, *, bold: bool = False, fallback_fill=None) -> None:
    """Отдельное оформление ячейки отклонения: зелёный/красный фон."""
    fill = fallback_fill
    if isinstance(value, (int, float)):
        if value > 0:
            fill = POSITIVE_FILL
        elif value < 0:
            fill = NEGATIVE_FILL
    style_cell(cell, bold=bold, fill=fill, center=True)
    if isinstance(value, (int, float)):
        cell.number_format = excel_number_format_for_value(value)
        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)


def style_value_cell(cell, value: object, *, bold: bool = False, fill=None, comparison: bool = False) -> None:
    """Оформление ячейки значения с числовым форматом и визуальным отделением comparison-столбцов."""
    effective_fill = COMPARISON_DATA_FILL if comparison else fill
    style_cell(cell, bold=bold, fill=effective_fill, center=not isinstance(value, (int, float)))
    if isinstance(value, (int, float)):
        cell.number_format = excel_number_format_for_value(value)
        cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)


def style_row(ws, row_number: int, max_col: int, *, bold: bool = False, fill=None, center: bool = False) -> None:
    """Применение стиля ко всей строке."""
    for col in range(1, max_col + 1):
        style_cell(ws.cell(row=row_number, column=col), bold=bold, fill=fill, center=center)


def style_separator_cell(cell) -> None:
    """Оформление пустой колонки-разделителя внутри широкой таблицы."""
    cell.value = None
    cell.font = Font(name="Calibri", size=11, bold=False)
    cell.border = SEPARATOR_BORDER
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
    cell.fill = SEPARATOR_FILL


def triplet_has_extra_content(triplet: Dict[str, object]) -> bool:
    """Есть ли в тройке дополнительные сравнительные значения помимо base/report/diff."""
    for key, value in triplet.items():
        if str(key).startswith("_"):
            continue
        if key in {"base", "report", "diff"}:
            continue
        if value not in (None, "", MISSING_MARKER):
            return True
    return False


def triplet_is_placeholder(triplet: Dict[str, object]) -> bool:
    """Проверка, что тройка значений полностью является маркером «х»."""
    return (
        triplet.get("base") == MISSING_MARKER
        and triplet.get("report") == MISSING_MARKER
        and triplet.get("diff", MISSING_MARKER) in (MISSING_MARKER, "", None)
        and not triplet_has_extra_content(triplet)
    )


def metrics_are_all_placeholders(metrics: Dict[str, Dict[str, object]]) -> bool:
    """Строка полностью состоит из маркеров отсутствия детализации по НП."""
    return bool(metrics) and all(triplet_is_placeholder(triplet) for triplet in metrics.values())


def observed_triplet(
    base_value: float,
    report_value: float,
    base_exists: bool,
    report_exists: bool,
    missing_marker: str,
) -> Dict[str, object]:
    """Тройка значений с честным различением отсутствия источника и числового нуля."""
    return {
        "base": render_value(base_value, base_exists, missing_marker),
        "report": render_value(report_value, report_exists, missing_marker),
        "diff": render_diff(base_value, report_value, base_exists, report_exists, missing_marker),
        "_base_exists": bool(base_exists),
        "_report_exists": bool(report_exists),
        "_diff_exists": bool(base_exists and report_exists),
    }


def triplet_is_noninformative(triplet: Dict[str, object]) -> bool:
    """Проверка, что метрика не несёт содержательных данных для строки НП."""
    return (
        (
            triplet.get("base") == MISSING_MARKER
            or (triplet.get("base") in (None, "") and not triplet.get("_base_exists", False))
        )
        and (
            triplet.get("report") == MISSING_MARKER
            or (triplet.get("report") in (None, "") and not triplet.get("_report_exists", False))
        )
        and (
            triplet.get("diff") == MISSING_MARKER
            or (triplet.get("diff") in (None, "") and not triplet.get("_diff_exists", False))
        )
        and not triplet_has_extra_content(triplet)
    )


def metrics_are_all_noninformative(metrics: Dict[str, Dict[str, object]]) -> bool:
    """Строка НП полностью пустая/нулевая/placeholder и может быть свёрнута."""
    return bool(metrics) and all(triplet_is_noninformative(triplet) for triplet in metrics.values())


def is_collapsed_detail_placeholder_row(item: dict) -> bool:
    """Полностью пустая строка НП, которую нужно свернуть по outline-группе."""
    return item.get("row_kind") == "detail" and metrics_are_all_placeholders(item.get("metrics", {}))


def apply_collapsed_empty_detail_groups(ws, rows: List[dict], data_start_row: int) -> None:
    """Группирует и сворачивает только полностью пустые строки НП на уровне 1."""
    groups: List[Tuple[int, int]] = []
    group_start: Optional[int] = None

    for offset, item in enumerate(rows):
        excel_row = data_start_row + offset
        if is_collapsed_detail_placeholder_row(item):
            if group_start is None:
                group_start = excel_row
            continue

        if group_start is not None:
            groups.append((group_start, excel_row - 1))
            group_start = None

    if group_start is not None:
        groups.append((group_start, data_start_row + len(rows) - 1))

    if not groups:
        return

    ws.sheet_properties.outlinePr.summaryBelow = False
    for start_row, end_row in groups:
        for row_idx in range(start_row, end_row + 1):
            ws.row_dimensions[row_idx].outlineLevel = 1
            ws.row_dimensions[row_idx].hidden = True

        anchor_row = start_row - 1 if start_row > 1 else end_row + 1
        ws.row_dimensions[anchor_row].collapsed = True


def apply_collapsed_noninformative_detail_groups(ws, rows: List[dict], data_start_row: int) -> None:
    """Группирует и сворачивает строки НП, где по разделу нет содержательных данных."""
    groups: List[Tuple[int, int]] = []
    group_start: Optional[int] = None

    for offset, item in enumerate(rows):
        excel_row = data_start_row + offset
        should_collapse = item.get("row_kind") == "detail" and metrics_are_all_noninformative(item.get("metrics", {}))
        if should_collapse:
            if group_start is None:
                group_start = excel_row
            continue

        if group_start is not None:
            groups.append((group_start, excel_row - 1))
            group_start = None

    if group_start is not None:
        groups.append((group_start, data_start_row + len(rows) - 1))

    if not groups:
        return

    ws.sheet_properties.outlinePr.summaryBelow = False
    for start_row, end_row in groups:
        for row_idx in range(start_row, end_row + 1):
            ws.row_dimensions[row_idx].outlineLevel = 1
            ws.row_dimensions[row_idx].hidden = True

        anchor_row = start_row - 1 if start_row > 1 else end_row + 1
        ws.row_dimensions[anchor_row].collapsed = True


def empty_triplet() -> Dict[str, object]:
    """Тройка маркеров отсутствия для справочных строк без числового наполнения."""
    return placeholder_triplet()


def comparison_year_label(year: Optional[int]) -> str:
    """Человекочитаемая подпись года comparison-источника."""
    return str(year) if year is not None else "год ?"


def comparison_metric_label(label: str) -> str:
    """Короткая метка конкретной comparison-метрики без префикса источника."""
    text = normalize_text(label)
    if ":" in text:
        return text.split(":", 1)[1].strip()
    return text


def detect_comparison_scope(file_name: str, sheet_name: Optional[str] = None, title_text: str = "") -> str:
    """Выделение краткого scope comparison-таблицы для разведения «всего/города/село/регион»."""
    haystack = " ".join(filter(None, [normalize_text(file_name).lower(), normalize_text(sheet_name).lower(), normalize_text(title_text).lower()]))
    if "городских населенных пункт" in haystack or re.search(r"\bгорода\b", haystack):
        return "города"
    if "сельских населенных пункт" in haystack or re.search(r"\bсело\b|\bсела\b", haystack):
        return "село"
    if re.search(r"\bвсего\b", haystack):
        return "всего"
    if "регион" in haystack or "област" in haystack:
        return "регион"
    return ""


def comparison_scope_allows_total_match(scope: str) -> bool:
    """Нужно ли искать в comparison-таблице значение для строки МО-итога."""
    normalized_scope = normalize_text(scope).lower()
    if normalized_scope in {"города", "село"}:
        return False
    return True


def comparison_scope_allows_detail_match(scope: str) -> bool:
    """Нужно ли искать в comparison-таблице значения по строкам населённых пунктов."""
    normalized_scope = normalize_text(scope).lower()
    if normalized_scope in {"всего", "регион"}:
        return False
    return True


def build_comparison_header_parts(
    source_type: str,
    year: Optional[int],
    label: str,
    *,
    file_name: str = "",
    sheet_name: str = "",
    title_text: str = "",
) -> Tuple[str, str, str]:
    """Разложение comparison-заголовка на источник, метрику и полную подпись."""
    metric_label = comparison_metric_label(label)
    scope = detect_comparison_scope(file_name, sheet_name, title_text)
    source_header = f"{source_type} {comparison_year_label(year)}"
    if scope:
        source_header += f" • {scope}"
    return source_header, metric_label, f"{source_header}\n{metric_label}"


def same_value(a: object, b: object) -> bool:
    """Сравнение значений для strict-validator с учётом float-точности и пустых ячеек."""
    if a in (None, "") and b in (None, ""):
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(float(a) - float(b)) < 1e-9
    return a == b


def empty_metrics(metrics: List[dict]) -> Dict[str, Dict[str, object]]:
    """Набор пустых троек по всем показателям раздела."""
    return {f"m{idx}": empty_triplet() for idx, _ in enumerate(metrics)}


def mark_inactive_type_row(row: dict) -> dict:
    """Визуально помечает строку неактуального типа МО."""
    note = " — тип неактуален для данного МО"
    if note not in row["name"]:
        row["name"] += note
    row["style_hint"] = "inactive"
    return row


def build_absent_detail_note_row(metrics: List[dict], mo_oktmo: str, omitted_count: int) -> dict:
    """Компактная строка-пояснение вместо множества полностью пустых строк НП."""
    return {
        "name": (
            f"Показаны только населённые пункты с данными. По остальным {omitted_count} НП "
            "в ПБД по этому разделу были бы только «х»."
        ),
        "row_label": "справка",
        "mo_oktmo": mo_oktmo,
        "settlement_oktmo": "—",
        "metrics": empty_metrics(metrics),
        "row_kind": "note",
    }


def build_unmatched_oktmo_note_row(metrics: List[dict], mo_oktmo: str, unmatched_count: int) -> dict:
    """Справочная строка о raw _2-ОКТМО, не вошедших в детализацию по справочнику."""
    noun = "кодов ОКТМО" if unmatched_count != 1 else "код ОКТМО"
    return {
        "name": (
            f"Справка: {unmatched_count} {noun} из raw _2 не вошли в детализацию, "
            "потому что отсутствуют или не относятся к выбранному МО в oktmo3.xlsx."
        ),
        "row_label": "справка",
        "mo_oktmo": mo_oktmo,
        "settlement_oktmo": "—",
        "metrics": empty_metrics(metrics),
        "row_kind": "note",
    }


def metric_group_key(metric: dict) -> str:
    """Нормализованный ключ группы показателя для цветового разделения шапки."""
    return normalize_text(metric.get("group"))


def metric_group_fill_map(metrics: List[dict]) -> Dict[str, Tuple[PatternFill, PatternFill]]:
    """Подбор пар заливок для логических групп показателей в шапке таблицы."""
    groups: List[str] = []
    for metric in metrics:
        key = metric_group_key(metric)
        if key and key not in groups:
            groups.append(key)

    fill_map: Dict[str, Tuple[PatternFill, PatternFill]] = {}
    for idx, key in enumerate(groups):
        fill_map[key] = (
            GROUP_HEADER_FILLS[idx % len(GROUP_HEADER_FILLS)],
            GROUP_SUBHEADER_FILLS[idx % len(GROUP_SUBHEADER_FILLS)],
        )
    return fill_map


def build_comparison_sources_summary(comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]]) -> str:
    """Краткий список использованных внешних comparison-источников для provenance-блока."""
    if not comparison_columns_by_metric:
        return "без внешних сравнительных таблиц"
    labels: List[str] = []
    for columns in comparison_columns_by_metric.values():
        for column in columns:
            label = normalize_text(column.source_header) or normalize_text(column.subheader)
            if label and label not in labels:
                labels.append(label)
    summary = "; ".join(labels) if labels else "без внешних сравнительных таблиц"
    return summary[:220]


def write_provenance_block(
    ws,
    mo: dict,
    base_year: int,
    report_year: int,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """Компактный provenance-блок в верхней части листа."""
    summary = build_comparison_sources_summary(comparison_columns_by_metric)
    values = {
        "H3": "Годы",
        "I3": f"{base_year} → {report_year}",
        "J3": "Сравнительные таблицы",
        "H4": "Источник",
        "I4": "ПБД + МО.xlsx + oktmo3.xlsx",
    }
    ws.merge_cells("K3:M3")
    ws["K3"] = summary
    style_cell(ws["K3"], fill=PROVENANCE_FILL)
    ws.merge_cells("J4:M4")
    ws["J4"] = "Строгий режим: без искусственных нулей, пустые и неприменимые значения = х"
    style_cell(ws["J4"], fill=PROVENANCE_FILL)

    bold_cells = {"H3", "J3", "H4"}
    for cell_ref, value in values.items():
        ws[cell_ref] = value
        style_cell(ws[cell_ref], bold=cell_ref in bold_cells, fill=PROVENANCE_FILL)


def row_validation_caption(item: dict) -> str:
    """Короткая подпись строки для сообщений логической валидации."""
    name = normalize_text(item.get("name")) or "без названия"
    row_label = normalize_text(item.get("row_label"))
    return f"{name} [строка {row_label}]" if row_label else name


def metric_period_value(item: dict, metric_idx: int, period_key: str) -> Optional[float]:
    """Числовое значение метрики строки за период либо None, если его нет."""
    triplet = item.get("metrics", {}).get(f"m{metric_idx}", {})
    value = triplet.get(period_key)
    return float(value) if isinstance(value, (int, float)) else None


def build_section_issue_note_row(metrics: List[dict], source_item: dict, message: str) -> dict:
    """Строка-пояснение о найденной неточности прямо внутри таблицы."""
    source_name = normalize_text(source_item.get("name")) or "без названия"
    source_row = normalize_text(source_item.get("row_label")) or "?"
    return {
        "name": f"⚠ Проверка строки {source_row} ({source_name}): {message}",
        "row_label": "пояснение",
        "mo_oktmo": source_item.get("mo_oktmo", ""),
        "settlement_oktmo": "—",
        "metrics": empty_metrics(metrics),
        "row_kind": "note",
    }


def collect_section4_dynamic_issues(rows: List[dict]) -> List[dict]:
    """Сбор логических неточностей раздела 4 без остановки генерации файла."""
    issues: List[dict] = []
    period_labels = {"base": "базовый год", "report": "отчётный год"}

    def check_not_greater(item: dict, smaller_idx: int, larger_idx: int, period_key: str, smaller_label: str, larger_label: str) -> None:
        smaller_value = metric_period_value(item, smaller_idx, period_key)
        larger_value = metric_period_value(item, larger_idx, period_key)
        if smaller_value is None or larger_value is None:
            return
        if smaller_value > larger_value + 1e-9:
            message = (
                f"{smaller_label} ({period_labels[period_key]}) не может быть больше показателя «{larger_label}» "
                f"({smaller_value} > {larger_value})."
            )
            issues.append({
                "row_id": id(item),
                "message": message,
                "full_message": f"{row_validation_caption(item)}: {message}",
            })

    def check_zero_parent(item: dict, parent_idx: int, child_indices: List[int], period_key: str, parent_label: str, child_labels: List[str]) -> None:
        parent_value = metric_period_value(item, parent_idx, period_key)
        if parent_value is not None and parent_value > 1e-9:
            return
        for child_idx, child_label in zip(child_indices, child_labels):
            child_value = metric_period_value(item, child_idx, period_key)
            if child_value is not None and child_value > 1e-9:
                message = (
                    f"показатель «{child_label}» ({period_labels[period_key]}) не может быть положительным, "
                    f"если «{parent_label}» отсутствует или равно 0."
                )
                issues.append({
                    "row_id": id(item),
                    "message": message,
                    "full_message": f"{row_validation_caption(item)}: {message}",
                })

    relevant_rows = [
        item for item in rows
        if item.get("row_kind") not in {"control", "note"}
    ]

    for item in relevant_rows:
        for period_key in ("base", "report"):
            check_not_greater(
                item, 1, 0, period_key,
                "Общая протяженность освещенных частей улиц, проездов, набережных, км",
                "Общая протяженность улиц, проездов, набережных, км",
            )
            check_not_greater(
                item, 4, 2, period_key,
                "Из них на объекты обработки отходов, тыс. м3",
                "Вывезено за год твердых коммунальных отходов, тыс. м3",
            )
            check_not_greater(
                item, 5, 3, period_key,
                "Из них на объекты обработки отходов, тыс. т",
                "Вывезено за год твердых коммунальных отходов, тыс. т",
            )
            check_not_greater(
                item, 9, 8, period_key,
                "Из них мощностью до 3 Гкал/ч, ед",
                "Число источников теплоснабжения, ед",
            )
            check_not_greater(
                item, 11, 10, period_key,
                "В том числе нуждающихся в замене, м",
                "Протяженность тепловых и паровых сетей, м",
            )
            check_not_greater(
                item, 14, 13, period_key,
                "В том числе нуждающейся в замене водопроводной сети, м",
                "Одиночное протяжение уличной водопроводной сети, м",
            )
            check_not_greater(
                item, 18, 17, period_key,
                "В том числе нуждающейся в замене канализационной сети, м",
                "Одиночное протяжение уличной канализационной сети, м",
            )

            check_zero_parent(
                item, 10, [11, 12], period_key,
                "Протяженность тепловых и паровых сетей, м",
                [
                    "В том числе нуждающихся в замене, м",
                    "Тепловые и паровые сети, замененные и отремонтированные за год, м",
                ],
            )
            check_zero_parent(
                item, 13, [14, 15], period_key,
                "Одиночное протяжение уличной водопроводной сети, м",
                [
                    "В том числе нуждающейся в замене водопроводной сети, м",
                    "Водопроводная сеть, замененная и отремонтированная за год, м",
                ],
            )
            check_zero_parent(
                item, 17, [18, 19], period_key,
                "Одиночное протяжение уличной канализационной сети, м",
                [
                    "В том числе нуждающейся в замене канализационной сети, м",
                    "Канализационная сеть, замененная и отремонтированная за год, м",
                ],
            )

    return issues


def validate_section4_dynamic_rules(rows: List[dict]) -> List[str]:
    """Текстовая форма логических проверок Раздела 4 для отладки и диагностики."""
    return [issue["full_message"] for issue in collect_section4_dynamic_issues(rows)]


def append_section4_dynamic_issue_notes(rows: List[dict]) -> List[dict]:
    """Добавление в раздел 4 поясняющих строк о логических неточностях без остановки генерации."""
    issues = collect_section4_dynamic_issues(rows)
    if not issues:
        return rows

    issues_by_row_id: Dict[int, List[dict]] = OrderedDict()
    for issue in issues:
        issues_by_row_id.setdefault(int(issue["row_id"]), []).append(issue)

    annotated_rows: List[dict] = []
    for item in rows:
        annotated_rows.append(item)
        for issue in issues_by_row_id.get(id(item), []):
            annotated_rows.append(build_section_issue_note_row(SECTION_4_METRICS, item, str(issue["message"])))
    return annotated_rows


def validate_sheet_rows_against_expected(
    ws,
    metrics: List[dict],
    rows: List[dict],
    *,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
    group_break_after: Optional[Union[int, Iterable[int]]] = None,
    data_start_row: int = 8,
) -> List[str]:
    """Strict-validator: сверка записанных ячеек книги с ожидаемыми строками отчёта."""
    errors: List[str] = []
    group_breaks = {idx for idx in normalize_group_breaks(group_break_after) if 0 < idx < len(metrics)}
    for row_offset, item in enumerate(rows):
        excel_row = data_start_row + row_offset
        expected_static = [item["name"], item["row_label"], item["mo_oktmo"], item["settlement_oktmo"]]
        for col_idx, expected in enumerate(expected_static, start=1):
            actual = ws.cell(excel_row, col_idx).value
            if not same_value(actual, expected):
                errors.append(f"{ws.title}!{get_column_letter(col_idx)}{excel_row}: ожидалось {expected!r}, получено {actual!r}")
        col = 5
        for metric_index, metric in enumerate(metrics, start=1):
            triplet = item["metrics"][f"m{metric_index - 1}"]
            expected_values = [triplet.get("base"), triplet.get("report"), triplet.get("diff")]
            for offset, expected in enumerate(expected_values):
                actual = ws.cell(excel_row, col + offset).value
                if actual in (None, "") and expected == MISSING_MARKER:
                    errors.append(f"{ws.title}!{get_column_letter(col + offset)}{excel_row}: пусто вместо 'х'")
                elif not same_value(actual, expected):
                    errors.append(f"{ws.title}!{get_column_letter(col + offset)}{excel_row}: ожидалось {expected!r}, получено {actual!r}")
            extra_columns = (comparison_columns_by_metric or {}).get(metric_to_ref_key(metric), [])
            extra_start = col + 3
            for extra_offset, comparison_column in enumerate(extra_columns):
                expected = triplet.get(comparison_column.id, MISSING_MARKER)
                actual = ws.cell(excel_row, extra_start + extra_offset).value
                if actual in (None, "") and expected == MISSING_MARKER:
                    errors.append(f"{ws.title}!{get_column_letter(extra_start + extra_offset)}{excel_row}: пусто вместо 'х'")
                elif not same_value(actual, expected):
                    errors.append(f"{ws.title}!{get_column_letter(extra_start + extra_offset)}{excel_row}: ожидалось {expected!r}, получено {actual!r}")
            col += 3 + len(extra_columns)
            if metric_index in group_breaks:
                col += 1
    return errors


def validate_generated_workbook_object(
    wb: Workbook,
    selected_mos: List[dict],
    base_year: int,
    report_year: int,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    sopr_agg: Optional[SoprAggregator] = None,
    comparison_columns_by_section: Optional[Dict[int, Dict[str, List[ComparisonValueColumn]]]] = None,
) -> None:
    """Постгенерационный strict-validator книги."""
    comparison_columns_by_section = comparison_columns_by_section or {}
    multiple_mo = len(selected_mos) > 1
    errors: List[str] = []
    for mo in selected_mos:
        for section_no in range(1, 7):
            sheet_name = make_section_sheet_name(mo["name"], section_no) if multiple_mo else f"Раздел {section_no}"
            ws = wb[sheet_name]
            cmp_map = comparison_columns_by_section.get(section_no, {})
            if section_no == 1:
                metrics, rows = SECTION_1_METRICS, build_section1_rows(mo, oktmo3_df, base_agg, report_agg)[0]
                group_break_after = None
            elif section_no == 2:
                metrics, rows = SECTION_2_METRICS, build_section2_rows(mo, oktmo3_df, base_agg, report_agg)
                group_break_after = SECTION_2_GROUP_BREAK_AFTER
            elif section_no == 3:
                metrics, rows = SECTION_3_METRICS, build_section3_rows(mo, oktmo3_df, base_agg, report_agg)
                group_break_after = SECTION_3_GROUP_BREAK_AFTER
            elif section_no == 4:
                metrics, rows = SECTION_4_METRICS, build_section4_rows(mo, oktmo3_df, base_agg, report_agg, sopr_agg=sopr_agg)
                group_break_after = SECTION_4_GROUP_BREAK_AFTER
            elif section_no == 5:
                metrics, rows = SECTION_5_METRICS, build_section5_rows(mo, oktmo3_df, base_agg, report_agg)
                group_break_after = None
            else:
                metrics, rows = SECTION_6_METRICS, build_section6_rows(mo, oktmo3_df, base_agg, report_agg)
                group_break_after = None
            apply_comparison_columns_to_rows(mo, metrics, rows, cmp_map,  base_year=base_year, report_year=report_year,)
            errors.extend(
                validate_sheet_rows_against_expected(
                    ws,
                    metrics,
                    rows,
                    comparison_columns_by_metric=cmp_map,
                    group_break_after=group_break_after,
                )
            )
    if errors:
        raise ValueError("Строгая проверка обнаружила ошибки в сгенерированной книге:\n" + "\n".join(errors[:80]))


def download_local_file(path: str) -> Optional[bytes]:
    """Чтение локального файла, если он существует."""
    file_path = Path(path)
    if file_path.exists():
        return file_path.read_bytes()
    return None


def read_excel_first_sheet(file_bytes: bytes) -> pd.DataFrame:
    """Базовое чтение первого листа Excel-файла в DataFrame без Streamlit-зависимостей."""
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=0, dtype=object)


def _streamlit_runtime_available() -> bool:
    """Есть ли активный runtime Streamlit для безопасного использования cache_data."""
    try:
        runtime_module = getattr(st, "runtime", None)
        exists_fn = getattr(runtime_module, "exists", None)
        return bool(callable(exists_fn) and exists_fn())
    except Exception:
        return False


if _streamlit_runtime_available():
    read_excel_first_sheet_cached = st.cache_data(show_spinner=False)(read_excel_first_sheet)
else:
    def read_excel_first_sheet_cached(file_bytes: bytes) -> pd.DataFrame:
        """Чтение Excel без Streamlit-cache в CLI/тестовом режиме."""
        return read_excel_first_sheet(file_bytes)


def infer_year_from_df(df: pd.DataFrame, filename: str) -> Tuple[Optional[int], str]:
    """Строгое определение года только из колонки ПБД."""
    try:
        year_col = find_column(
            df,
            ["Год отчетного периода", "Год отчётного периода", "Отчетный год", "Отчётный год"],
            field_label="Год отчетного периода",
            required=True,
        )
        numeric = pd.to_numeric(df[year_col], errors="coerce").dropna().astype(int)
        if not numeric.empty:
            uniq = sorted(numeric.unique().tolist())
            if len(uniq) == 1:
                return uniq[0], "Год найден в колонке"
            return None, f"В колонке найдено несколько лет: {uniq}. Файл не может быть обработан автоматически"
    except ValueError as exc:
        return None, f"В файле {filename} не найдена или неоднозначно определена колонка года: {exc}"

    return None, f"В файле {filename} не найдена колонка «Год отчетного периода»"


def extract_year_from_text(text: str) -> Optional[int]:
    """Поиск года в имени файла/заголовке сравнительной таблицы."""
    years = re.findall(r"(?<!\d)(20\d{2})(?!\d)", normalize_text(text))
    if not years:
        return None
    unique_years = []
    for year in years:
        if year not in unique_years:
            unique_years.append(year)
    return int(unique_years[0])


COMPARISON_NAME_STOPWORDS = {
    "администрация",
    "муниципального",
    "муниципальный",
    "муниципальное",
    "образование",
    "образования",
    "городского",
    "городской",
    "округа",
    "округ",
    "района",
    "район",
    "города",
    "город",
    "области",
    "область",
    "нижегородской",
    "нижегородская",
    "г",
    "рп",
    "пгт",
    "с",
    "д",
    "п",
    "пос",
    "поселения",
    "поселение",
    "поселок",
    "посёлок",
    "деревня",
    "село",
    "сельского",
    "сельский",
    "сельское",
    "сельсовет",
    "сельсовета",
    "рабочий",
}


def normalize_name_for_match(value: object) -> str:
    """Нормализация названий МО/НП для сопоставления со сравнительными таблицами."""
    text = normalize_text(value).lower().replace("ё", "е")
    text = re.sub(r"[\"'`«»()\[\],.;:!?/\\-]+", " ", text)
    tokens: List[str] = []
    for token in re.findall(r"[0-9a-zа-я]+", text):
        if token in COMPARISON_NAME_STOPWORDS:
            continue
        if token.endswith("ого") or token.endswith("его"):
            token = token[:-3] + "ий"
        elif token.endswith("ому") or token.endswith("ему"):
            token = token[:-3] + "ий"
        tokens.append(token)
    return " ".join(tokens).strip()


def unique_nonempty_texts(values: Iterable[object]) -> List[str]:
    """Удаление пустых и повторяющихся текстовых вариантов с сохранением порядка."""
    result: List[str] = []
    for value in values:
        text = normalize_text(value)
        if text and text not in result:
            result.append(text)
    return result


def build_name_match_variants(value: object) -> List[str]:
    """Варианты имени для сопоставления: базовый, до запятой и до скобки."""
    raw_text = normalize_text(value)
    if not raw_text:
        return []

    variants = [normalize_name_for_match(raw_text)]
    compact_text = re.sub(r"\s+", " ", raw_text).strip()
    for separator in (",", "("):
        if separator in compact_text:
            variants.append(normalize_name_for_match(compact_text.split(separator, 1)[0]))

    return unique_nonempty_texts(variants)


def comparison_name_signature(value: object) -> Tuple[str, ...]:
    """Нормализованная сигнатура имени без учёта порядка служебных токенов."""
    tokens = [token for token in normalize_name_for_match(value).split() if token]
    return tuple(sorted(dict.fromkeys(tokens)))


def resolve_comparison_values(values: Iterable[Optional[float]]) -> Optional[float]:
    """Разрешение набора значений одной строки: допускается только одно числовое значение."""
    unique_values: List[float] = []
    for value in values:
        if value is None:
            continue
        numeric = round(float(value), 4)
        if not any(abs(numeric - existing) < 1e-9 for existing in unique_values):
            unique_values.append(numeric)
            if len(unique_values) > 1:
                return None
    return unique_values[0] if unique_values else None


def build_comparison_value_buckets(column: ComparisonValueColumn) -> Dict[str, List[Optional[float]]]:
    """Группировка строк comparison-таблицы по нормализованному имени без суммирования дублей."""
    buckets: Dict[str, List[Optional[float]]] = OrderedDict()
    for row_key, value in column.row_values:
        if not row_key:
            continue
        buckets.setdefault(row_key, []).append(None if value is None else float(value))
    return buckets


def token_overlap_ratio(left: Tuple[str, ...], right: Tuple[str, ...]) -> float:
    """Доля общих значимых токенов двух имён."""
    left_set, right_set = set(left), set(right)
    if not left_set or not right_set:
        return 0.0
    return len(left_set & right_set) / max(len(left_set), len(right_set))


def smaller_signature_covered(left: Tuple[str, ...], right: Tuple[str, ...]) -> bool:
    """Покрывается ли меньшая сигнатура большей полностью."""
    left_set, right_set = set(left), set(right)
    if not left_set or not right_set:
        return False
    smaller, larger = (left_set, right_set) if len(left_set) <= len(right_set) else (right_set, left_set)
    return smaller.issubset(larger)


def comparison_title_text(df: pd.DataFrame, max_rows: int = 8, max_cols: int = 6) -> str:
    """Сжатый текст заголовочной части сравнительной таблицы."""
    parts: List[str] = []
    rows = min(max_rows, len(df.index))
    cols = min(max_cols, len(df.columns))
    for row_idx in range(rows):
        for col_idx in range(cols):
            text = normalize_text(df.iat[row_idx, col_idx]).lower()
            if text:
                parts.append(text)
    return " ".join(parts)


def comparison_spec_matches_title(title_text: str, spec: dict) -> bool:
    """Проверка, подходит ли спецификация к заголовку файла."""
    match_all = spec.get("match_all", [])
    match_any = spec.get("match_any", [])
    match_exclude = spec.get("match_exclude", [])
    if match_all and not all(fragment in title_text for fragment in match_all):
        return False
    if match_any and not any(fragment in title_text for fragment in match_any):
        return False
    if match_exclude and any(fragment in title_text for fragment in match_exclude):
        return False
    return True


def find_comparison_header_row(df: pd.DataFrame) -> Optional[int]:
    """Поиск строки с буквенно-числовой шапкой вида A / 1 / 2 / ..."""
    max_rows = min(20, len(df.index))
    for row_idx in range(max_rows):
        first_cell = normalize_text(df.iat[row_idx, 0]).lower()
        if first_cell in {"a", "а"}:
            return row_idx
    return None


def build_comparison_header_texts(df: pd.DataFrame, header_row_idx: int) -> Dict[int, str]:
    """Текстовые описания столбцов сравнительной таблицы по многострочной шапке."""
    header_texts: Dict[int, str] = {}
    for col_idx in range(df.shape[1]):
        parts: List[str] = []
        for row_idx in range(header_row_idx):
            text = normalize_text(df.iat[row_idx, col_idx]).lower()
            if text:
                parts.append(text)
        header_texts[col_idx] = " ".join(parts)
    return header_texts


def comparison_column_matches_header(header_text: str, rule: dict) -> bool:
    """Проверка, соответствует ли столбец заданному правилу распознавания."""
    if rule.get("header_all") and not all(fragment in header_text for fragment in rule["header_all"]):
        return False
    if rule.get("header_any") and not any(fragment in header_text for fragment in rule["header_any"]):
        return False
    if any(fragment in header_text for fragment in rule.get("header_exclude", [])):
        return False
    return True


def find_best_comparison_column(header_texts: Dict[int, str], rule: dict, used_columns: Set[int]) -> Optional[int]:
    """Подбор наиболее подходящего столбца сравнительной таблицы по шапке."""
    candidates: List[Tuple[int, int]] = []
    for col_idx, header_text in header_texts.items():
        if col_idx == 0 or col_idx in used_columns:
            continue
        if not comparison_column_matches_header(header_text, rule):
            continue
        score = 0
        score += sum(1 for fragment in rule.get("header_all", []) if fragment in header_text)
        score += sum(1 for fragment in rule.get("header_any", []) if fragment in header_text)
        candidates.append((score, col_idx))

    if not candidates:
        return None
    candidates.sort(key=lambda item: (-item[0], item[1]))
    return candidates[0][1]


def build_comparison_subheader(source_type: str, year: Optional[int], label: str) -> str:
    """Подзаголовок дополнительного сравнительного столбца."""
    year_label = str(year) if year is not None else "год ?"
    return f"{source_type} {year_label}\n{label}"


def detect_comparison_spec_for_workbook(file_bytes: bytes) -> Tuple[Optional[dict], Optional[str], Optional[pd.DataFrame], str]:
    """Поиск подходящей спецификации и листа в загруженной сравнительной книге."""
    excel = pd.ExcelFile(io.BytesIO(file_bytes))
    best_match: Optional[Tuple[int, dict, str, pd.DataFrame, str]] = None

    for sheet_name in excel.sheet_names:
        df = excel.parse(sheet_name=sheet_name, header=None, dtype=object)
        title_text = comparison_title_text(df)
        for spec in COMPARISON_TABLE_SPECS:
            if not comparison_spec_matches_title(title_text, spec):
                continue
            score = sum(1 for fragment in spec.get("match_any", []) if fragment in title_text)
            score += sum(1 for fragment in spec.get("match_all", []) if fragment in title_text)
            if best_match is None or score > best_match[0]:
                best_match = (score, spec, sheet_name, df, title_text)

    if best_match is None:
        return None, None, None, "Не удалось распознать тип сравнительной таблицы по заголовку листов"

    _, spec, sheet_name, df, title_text = best_match
    return spec, sheet_name, df, title_text


def parse_comparison_upload(file_name: str, file_bytes: bytes) -> ComparisonUploadParse:
    """Разбор одного загруженного файла сравнительной таблицы."""
    spec, sheet_name, df, title_text = detect_comparison_spec_for_workbook(file_bytes)
    if spec is None or df is None or sheet_name is None:
        return ComparisonUploadParse(
            file_name=file_name,
            year=extract_year_from_text(file_name),
            source_type="Не распознан",
            columns=[],
            comment=title_text,
        )

    year = extract_year_from_text(f"{file_name} {sheet_name} {title_text}")
    scope = detect_comparison_scope(file_name, sheet_name, title_text)
    header_row_idx = find_comparison_header_row(df)
    if header_row_idx is None:
        return ComparisonUploadParse(
            file_name=file_name,
            year=year,
            source_type=spec["type_label"],
            columns=[],
            comment="Не найдена строка шапки с кодами столбцов A/1/2/...",
        )

    header_texts = build_comparison_header_texts(df, header_row_idx)
    used_columns: Set[int] = set()
    parsed_columns: List[ComparisonValueColumn] = []
    data_start_row = header_row_idx + 1

    for column_idx, rule in enumerate(spec["columns"], start=1):
        value_col_idx = find_best_comparison_column(header_texts, rule, used_columns)
        if value_col_idx is None:
            continue
        used_columns.add(value_col_idx)

        row_values: List[Tuple[str, Optional[float]]] = []
        row_captions: OrderedDict[str, str] = OrderedDict()
        multiplier = float(rule.get("multiplier", 1.0))
        for row_idx in range(data_start_row, len(df.index)):
            row_name = normalize_text(df.iat[row_idx, 0])
            if not row_name:
                continue
            row_key = normalize_name_for_match(row_name)
            if not row_key or row_key in {"a"}:
                continue
            row_captions.setdefault(row_key, row_name)
            raw_value = df.iat[row_idx, value_col_idx] if value_col_idx < df.shape[1] else None
            value_text = normalize_text(raw_value)
            value = None if value_text == "" else round(safe_float(raw_value) * multiplier, 4)
            row_values.append((row_key, value))

        metric_indicator, metric_dim_field, metric_dim_value = rule["metric_ref"]
        source_header, metric_label, subheader = build_comparison_header_parts(
            spec["type_label"],
            year,
            rule["label"],
            file_name=file_name,
            sheet_name=sheet_name,
            title_text=title_text,
        )
        parsed_columns.append(
            ComparisonValueColumn(
                id=f"cmp_{Path(file_name).stem}_{sheet_name}_{column_idx}",
                section_no=int(spec["section_no"]),
                metric_key=metric_ref_key(metric_indicator, metric_dim_field, metric_dim_value),
                subheader=subheader,
                source_header=source_header,
                metric_label=metric_label,
                source_type=spec["type_label"],
                year=year,
                file_name=file_name,
                row_values=row_values,
                scope=scope,
                row_captions=list(row_captions.items()),
            )
        )

    comment = (
        f"Распознан лист «{sheet_name}», тип «{spec['type_label']}», дополнительных столбцов: {len(parsed_columns)}"
        if parsed_columns
        else f"Лист «{sheet_name}» распознан как «{spec['type_label']}», но не удалось сопоставить столбцы"
    )
    return ComparisonUploadParse(
        file_name=file_name,
        year=year,
        source_type=spec["type_label"],
        columns=parsed_columns,
        comment=comment,
    )


def comparison_column_identity(column: ComparisonValueColumn) -> Tuple[int, str, str, Optional[int], str]:
    """Ключ уникальности comparison-столбца для дедупликации заголовков."""
    return (
        int(column.section_no),
        column.metric_key,
        normalize_text(column.source_type),
        column.year,
        normalize_text(column.subheader),
    )


def deduplicate_comparison_columns(columns: List[ComparisonValueColumn]) -> List[ComparisonValueColumn]:
    """Объединение дублирующихся comparison-столбцов и блокировка конфликтных коллизий."""
    grouped: Dict[Tuple[int, str, str, Optional[int], str], List[ComparisonValueColumn]] = {}
    for column in columns:
        grouped.setdefault(comparison_column_identity(column), []).append(column)

    deduplicated: List[ComparisonValueColumn] = []
    for identity, group in grouped.items():
        if len(group) == 1:
            deduplicated.append(group[0])
            continue

        merged_values: Dict[str, Optional[float]] = {}
        merged_captions: OrderedDict[str, str] = OrderedDict()
        source_files: List[str] = []
        for column in group:
            if column.file_name not in source_files:
                source_files.append(column.file_name)
            for row_key, row_caption in column.row_captions or []:
                if row_key and row_caption and row_key not in merged_captions:
                    merged_captions[row_key] = row_caption
            for row_key, value in column.row_values:
                if not row_key:
                    continue
                existing = merged_values.get(row_key)
                if existing is None:
                    merged_values[row_key] = value
                    continue
                if value is None:
                    continue
                if abs(float(existing) - float(value)) > 1e-9:
                    raise ValueError(
                        "Обнаружена коллизия сравнительных столбцов с одинаковым заголовком "
                        f"{identity[-1]!r} для одной и той же метрики. Файлы: {', '.join(source_files)}"
                    )

        first = group[0]
        deduplicated.append(
            ComparisonValueColumn(
                id=first.id,
                section_no=first.section_no,
                metric_key=first.metric_key,
                subheader=first.subheader,
                source_header=first.source_header,
                metric_label=first.metric_label,
                source_type=first.source_type,
                year=first.year,
                file_name="; ".join(source_files),
                row_values=sorted(merged_values.items(), key=lambda item: item[0]),
                scope=first.scope,
                row_captions=list(merged_captions.items()),
            )
        )

    deduplicated.sort(key=lambda column: (column.section_no, column.metric_key, column.source_type, column.year or 0, column.subheader))
    return deduplicated

def build_comparison_value_map(column: ComparisonValueColumn) -> Dict[str, Optional[float]]:
    """Разрешение значений comparison-таблицы по строкам без перетирания и без ложного суммирования дублей."""
    result: Dict[str, Optional[float]] = OrderedDict()
    for row_key, values in build_comparison_value_buckets(column).items():
        if row_key:
            result[row_key] = resolve_comparison_values(values)
    return result


def build_comparison_delta_columns(columns: List[ComparisonValueColumn]) -> List[ComparisonValueColumn]:
    grouped: Dict[Tuple[int, str, str, str, str], List[ComparisonValueColumn]] = {}

    for column in columns:
        if column.year is None:
            continue

        key = (
            int(column.section_no),
            normalize_text(column.metric_key),
            normalize_text(column.source_type),
            normalize_text(column.metric_label),
            normalize_text(column.scope),
        )
        grouped.setdefault(key, []).append(column)

    delta_columns: List[ComparisonValueColumn] = []

    for key, group in grouped.items():
        years = sorted({column.year for column in group if column.year is not None})

        if len(years) < 2:
            continue

        base_year = years[0]
        report_year = years[-1]

        base_column = next((c for c in group if c.year == base_year), None)
        report_column = next((c for c in group if c.year == report_year), None)

        if base_column is None or report_column is None:
            continue

        base_values = build_comparison_value_map(base_column)
        report_values = build_comparison_value_map(report_column)

        all_row_keys = sorted(set(base_values.keys()) | set(report_values.keys()))

        row_values: List[Tuple[str, Optional[float]]] = []

        for row_key in all_row_keys:
            base_value = base_values.get(row_key)
            report_value = report_values.get(row_key)

            if base_value is None or report_value is None:
                row_values.append((row_key, None))
            else:
                row_values.append((row_key, round(float(report_value) - float(base_value), 4)))

        section_no, metric_key, source_type, metric_label, scope = key
        scope_suffix = f" • {scope}" if scope else ""
        row_captions: OrderedDict[str, str] = OrderedDict()
        for column in (base_column, report_column):
            for row_key, row_caption in column.row_captions or []:
                if row_key and row_caption and row_key not in row_captions:
                    row_captions[row_key] = row_caption

        delta_columns.append(
            ComparisonValueColumn(
                id=f"cmp_delta_{section_no}_{abs(hash(metric_key + source_type + metric_label))}_{base_year}_{report_year}",
                section_no=section_no,
                metric_key=metric_key,
                subheader=f"{source_type}{scope_suffix} отклонение\n{report_year}-{base_year}\n{metric_label}",
                source_header=f"{source_type} отклонение {report_year}-{base_year}{scope_suffix}",
                metric_label=f"Отклонение {metric_label}",
                source_type=source_type,
                year=report_year,
                file_name=f"Расчёт: {report_column.file_name} - {base_column.file_name}",
                row_values=row_values,
                scope=scope,
                row_captions=list(row_captions.items()),
            )
        )

    return delta_columns

MO_COMPARISON_DIFF_PREFIX = "cmp_mo_diff__"


def build_mo_vs_comparison_diff_columns(columns: List[ComparisonValueColumn]) -> List[ComparisonValueColumn]:
    result: List[ComparisonValueColumn] = []

    for column in columns:
        if column.year is None:
            continue

        if str(column.id).startswith("cmp_delta_"):
            continue

        result.append(
            ComparisonValueColumn(
                id=f"{MO_COMPARISON_DIFF_PREFIX}{column.id}",
                section_no=column.section_no,
                metric_key=column.metric_key,
                subheader=f"Отклонение\n{column.source_header} - МО {column.year}\n{column.metric_label}",
                source_header=f"Отклонение {column.source_header} - МО {column.year}",
                metric_label=f"Отклонение {column.metric_label}",
                source_type=column.source_type,
                year=column.year,
                file_name=f"Расчёт: {column.file_name}",
                row_values=[],
                scope=column.scope,
                row_captions=column.row_captions,
            )
        )

    return result

def collect_parsed_comparison_columns(uploaded_files) -> Tuple[List[ComparisonValueColumn], pd.DataFrame]:
    """Чтение сравнительных таблиц без построения расчётных производных столбцов."""
    status_rows: List[dict] = []
    parsed_columns: List[ComparisonValueColumn] = []

    for uploaded in uploaded_files or []:
        try:
            source_bytes = uploaded.bytes_data if isinstance(uploaded, ReferenceFileState) else uploaded.getvalue()
            source_name = uploaded.name
            source_label = uploaded.source_label if isinstance(uploaded, ReferenceFileState) else "загружен пользователем"
            parsed = parse_comparison_upload(source_name, source_bytes)
            status_rows.append(
                {
                    "Имя файла": source_name,
                    "Источник": source_label,
                    "Год": parsed.year if parsed.year is not None else "—",
                    "Тип": parsed.source_type,
                    "Столбцов": len(parsed.columns),
                    "Статус": "✅ Готово" if parsed.columns else "⚠️ Частично",
                    "Комментарий": parsed.comment,
                }
            )
            parsed_columns.extend(parsed.columns)
        except Exception as exc:
            status_rows.append(
                {
                    "Имя файла": uploaded.name,
                    "Источник": uploaded.source_label if isinstance(uploaded, ReferenceFileState) else "загружен пользователем",
                    "Год": "—",
                    "Тип": "Ошибка",
                    "Столбцов": 0,
                    "Статус": "❌ Ошибка",
                    "Комментарий": str(exc),
                }
            )

    deduplicated_columns = deduplicate_comparison_columns(parsed_columns)
    return deduplicated_columns, pd.DataFrame(status_rows)


def collect_comparison_uploads(uploaded_files) -> Tuple[Dict[int, Dict[str, List[ComparisonValueColumn]]], pd.DataFrame]:
    """Чтение и группировка произвольного числа сравнительных таблиц."""
    columns_by_section: Dict[int, Dict[str, List[ComparisonValueColumn]]] = {}
    deduplicated_columns, status_df = collect_parsed_comparison_columns(uploaded_files)

    mo_diff_columns = build_mo_vs_comparison_diff_columns(deduplicated_columns)
    delta_columns = build_comparison_delta_columns(deduplicated_columns)

    all_columns: List[ComparisonValueColumn] = (
        deduplicated_columns
        + mo_diff_columns
        + delta_columns
    )

    for column in all_columns:
        columns_by_section.setdefault(column.section_no, {}).setdefault(column.metric_key, []).append(column)

    return columns_by_section, status_df



def discover_local_comparison_files() -> Dict[str, List[Path]]:
    """Поиск локальных сравнительных таблиц в каталогах flash."""
    discovered: Dict[str, List[Path]] = OrderedDict()
    for label, directory in LOCAL_COMPARISON_DIRS.items():
        root = Path(directory)
        files = []
        if root.exists():
            files = sorted(
                [path for path in root.rglob("*") if path.is_file() and path.suffix.lower() in COMPARISON_FILE_SUFFIXES],
                key=lambda path: str(path).lower(),
            )
        discovered[label] = files
    return discovered


def build_local_comparison_option_map(local_catalog: Dict[str, List[Path]]) -> Dict[str, Path]:
    """Плоская карта опций выбора локальных сравнительных файлов."""
    option_map: Dict[str, Path] = OrderedDict()
    for label, files in local_catalog.items():
        root = Path(LOCAL_COMPARISON_DIRS[label])
        for file_path in files:
            try:
                relative_name = file_path.relative_to(root).as_posix()
            except Exception:
                relative_name = file_path.name
            option_label = f"[{label}] {relative_name}"
            option_map[option_label] = file_path
    return option_map


def build_comparison_sources(uploaded_files, selected_local_options: List[str], local_option_map: Dict[str, Path]) -> List[ReferenceFileState]:
    """Объединение загруженных и локально выбранных сравнительных таблиц."""
    sources: List[ReferenceFileState] = []
    for uploaded in uploaded_files or []:
        sources.append(ReferenceFileState(uploaded.name, uploaded.getvalue(), "загружен пользователем"))

    for option_label in selected_local_options or []:
        file_path = local_option_map.get(option_label)
        if file_path is None:
            continue
        sources.append(ReferenceFileState(option_label, file_path.read_bytes(), f"локальный файл ({file_path.parent.name})"))

    return sources


def display_safe_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Подготовка DataFrame для безопасного отображения в Streamlit без Arrow-конфликтов типов."""
    if df.empty:
        return df.copy()
    out = df.copy()
    for column in out.columns:
        out[column] = out[column].map(lambda value: "" if pd.isna(value) else str(value))
    return out


def comparison_group_label(source_type: str, scope: str) -> str:
    """Подпись логической группы для отдельного режима сравнения."""
    source = normalize_text(source_type) or "Неизвестный тип"
    scope_text = normalize_text(scope)
    return f"{source} • {scope_text}" if scope_text else source


def build_comparison_row_caption_map(columns: List[ComparisonValueColumn]) -> Dict[str, str]:
    """Восстановление исходных названий строк по нормализованным ключам."""
    captions: Dict[str, str] = OrderedDict()
    for column in columns:
        for row_key, row_caption in column.row_captions or []:
            clean_caption = normalize_text(row_caption)
            if row_key and clean_caption and row_key not in captions:
                captions[row_key] = clean_caption
    return captions


def make_unique_excel_sheet_name(name: str, used_names: Set[str]) -> str:
    """Безопасное уникальное имя листа Excel длиной до 31 символа."""
    base = re.sub(r'[:\\/?*\[\]]', " ", normalize_text(name)).strip() or "Сравнение"
    candidate = base[:31]
    counter = 2
    while candidate in used_names:
        suffix = f" ({counter})"
        candidate = (base[: max(1, 31 - len(suffix))] + suffix).strip()
        counter += 1
    used_names.add(candidate)
    return candidate


def build_standalone_comparison_reports(columns: List[ComparisonValueColumn]) -> OrderedDict[str, pd.DataFrame]:
    """Построение сравнительных таблиц по типу и scope для отдельного режима."""
    reports: OrderedDict[str, pd.DataFrame] = OrderedDict()
    comparable_columns = [column for column in columns if column.year is not None]
    grouped_columns: OrderedDict[Tuple[str, str], List[ComparisonValueColumn]] = OrderedDict()

    for column in sorted(
        comparable_columns,
        key=lambda item: (
            normalize_text(item.source_type),
            normalize_text(item.scope),
            normalize_text(item.metric_label),
            item.year or 0,
            normalize_text(item.file_name),
        ),
    ):
        group_key = (normalize_text(column.source_type), normalize_text(column.scope))
        grouped_columns.setdefault(group_key, []).append(column)

    for (source_type, scope), group_items in grouped_columns.items():
        years = sorted({int(column.year) for column in group_items if column.year is not None})
        if len(years) < 2:
            continue

        metric_groups: OrderedDict[Tuple[str, str], List[ComparisonValueColumn]] = OrderedDict()
        for column in group_items:
            metric_groups.setdefault((normalize_text(column.metric_key), normalize_text(column.metric_label)), []).append(column)

        row_caption_map = build_comparison_row_caption_map(group_items)
        result_rows: List[dict] = []

        for (_, metric_label), metric_columns in metric_groups.items():
            columns_by_year: Dict[int, ComparisonValueColumn] = {}
            for column in sorted(metric_columns, key=lambda item: (item.year or 0, normalize_text(item.file_name))):
                if column.year is not None and int(column.year) not in columns_by_year:
                    columns_by_year[int(column.year)] = column

            ordered_row_keys: List[str] = []
            for column in sorted(metric_columns, key=lambda item: (item.year or 0, normalize_text(item.file_name))):
                for row_key, _ in column.row_values:
                    if row_key and row_key not in ordered_row_keys:
                        ordered_row_keys.append(row_key)

            value_maps = {year: build_comparison_value_map(column) for year, column in columns_by_year.items()}

            for row_key in ordered_row_keys:
                row_result = {
                    "Строка": row_caption_map.get(row_key, row_key),
                    "Показатель": metric_label,
                }
                values_by_year: Dict[int, Optional[float]] = {}
                has_any_value = False

                for year in years:
                    value = value_maps.get(year, {}).get(row_key)
                    values_by_year[year] = value
                    if value is None:
                        row_result[str(year)] = MISSING_MARKER
                    else:
                        row_result[str(year)] = normalize_number(value)
                        has_any_value = True

                for idx in range(1, len(years)):
                    prev_year = years[idx - 1]
                    curr_year = years[idx]
                    prev_value = values_by_year.get(prev_year)
                    curr_value = values_by_year.get(curr_year)
                    diff_col = f"Отклонение {curr_year}-{prev_year}"
                    percent_col = f"% {curr_year}-{prev_year}"
                    row_result[diff_col] = MISSING_MARKER
                    row_result[percent_col] = MISSING_MARKER

                    if prev_value is None or curr_value is None:
                        continue

                    diff_value = normalize_number(float(curr_value) - float(prev_value))
                    row_result[diff_col] = diff_value
                    if abs(float(prev_value)) >= 1e-9:
                        row_result[percent_col] = normalize_number(diff_value / float(prev_value) * 100.0)

                if has_any_value:
                    result_rows.append(row_result)

        if result_rows:
            reports[comparison_group_label(source_type, scope)] = pd.DataFrame(result_rows)

    return reports


def build_standalone_comparison_workbook(reports: OrderedDict[str, pd.DataFrame], status_df: pd.DataFrame) -> bytes:
    """Формирование Excel-книги для отдельного режима сравнения."""
    output = io.BytesIO()
    used_sheet_names: Set[str] = set()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        if not status_df.empty:
            status_sheet_name = make_unique_excel_sheet_name("Статус", used_sheet_names)
            display_safe_dataframe(status_df).to_excel(writer, index=False, sheet_name=status_sheet_name)
        for label, df in reports.items():
            sheet_name = make_unique_excel_sheet_name(label, used_sheet_names)
            df.to_excel(writer, index=False, sheet_name=sheet_name)
    output.seek(0)
    return output.getvalue()


def _resolve_comparison_match_candidates(
    value_map: Dict[str, Union[Optional[float], List[Optional[float]]]],
    *,
    excluded_keys: Optional[Set[str]] = None,
) -> "OrderedDict[str, Optional[float]]":
    """Нормализация comparison-значений в форму key -> одно безопасно разрешённое значение."""
    resolved_map: "OrderedDict[str, Optional[float]]" = OrderedDict()
    blocked_keys = {key for key in (excluded_keys or set()) if key}
    for table_key, raw_value in value_map.items():
        if not table_key or table_key in blocked_keys:
            continue
        if isinstance(raw_value, list):
            resolved_map[table_key] = resolve_comparison_values(raw_value)
        elif raw_value is None:
            resolved_map[table_key] = None
        else:
            resolved_map[table_key] = round(float(raw_value), 4)
    return resolved_map


def _pick_unique_resolved_match(matches: Iterable[Tuple[str, Optional[float]]]) -> Optional[Tuple[str, float]]:
    """Возврат единственного однозначного совпадения key/value без коллизий по нескольким строкам."""
    unique_matches: "OrderedDict[str, Optional[float]]" = OrderedDict()
    for row_key, value in matches:
        if row_key and row_key not in unique_matches:
            unique_matches[row_key] = value

    resolved_items = [(row_key, value) for row_key, value in unique_matches.items() if value is not None]
    if len(resolved_items) != 1:
        return None

    row_key, value = resolved_items[0]
    return row_key, round(float(value), 4)


def _pick_best_scored_match(
    scored_matches: List[Tuple[str, float, float, float]],
    *,
    ratio_tolerance: float,
    overlap_tolerance: float,
) -> Optional[Tuple[str, float]]:
    """Выбор лучшего fuzzy-кандидата только если он явно лучше остальных."""
    if not scored_matches:
        return None

    scored_matches.sort(key=lambda item: (-item[1], -item[2], item[0]))
    best_key, best_ratio, best_overlap, best_value = scored_matches[0]

    if len(scored_matches) > 1:
        _, second_ratio, second_overlap, _ = scored_matches[1]
        if abs(best_ratio - second_ratio) < ratio_tolerance and abs(best_overlap - second_overlap) < overlap_tolerance:
            return None

    return best_key, round(float(best_value), 4)


def match_comparison_entry(
    value_map: Dict[str, Union[Optional[float], List[Optional[float]]]],
    candidates: List[str],
    *,
    min_ratio: float = 0.9,
    excluded_keys: Optional[Set[str]] = None,
) -> Optional[Tuple[str, float]]:
    """Осторожное сопоставление строки comparison-таблицы с возвратом ключа-источника и значения."""
    normalized_candidates = unique_nonempty_texts(
        variant
        for candidate in candidates
        for variant in build_name_match_variants(candidate)
    )
    if not normalized_candidates:
        return None

    resolved_map = _resolve_comparison_match_candidates(value_map, excluded_keys=excluded_keys)
    if not resolved_map:
        return None

    exact_match = _pick_unique_resolved_match(
        (candidate, resolved_map[candidate])
        for candidate in normalized_candidates
        if candidate in resolved_map
    )
    if exact_match is not None:
        return exact_match

    candidate_signatures = {
        candidate: comparison_name_signature(candidate)
        for candidate in normalized_candidates
    }

    signature_match = _pick_unique_resolved_match(
        (table_key, resolved_value)
        for table_key, resolved_value in resolved_map.items()
        if resolved_value is not None
        and any(comparison_name_signature(table_key) == signature for signature in candidate_signatures.values())
    )
    if signature_match is not None:
        return signature_match

    covered_matches: List[Tuple[str, float, float, float]] = []
    for table_key, resolved_value in resolved_map.items():
        if resolved_value is None:
            continue
        table_signature = comparison_name_signature(table_key)
        best_ratio = 0.0
        best_overlap = 0.0
        best_smaller_covered = False
        for candidate, candidate_signature in candidate_signatures.items():
            overlap = token_overlap_ratio(candidate_signature, table_signature)
            ratio = SequenceMatcher(None, candidate, table_key).ratio()
            if overlap > best_overlap or (abs(overlap - best_overlap) < 1e-9 and ratio > best_ratio):
                best_overlap = overlap
                best_ratio = ratio
                best_smaller_covered = smaller_signature_covered(candidate_signature, table_signature)
        if best_overlap >= 1.0 and best_smaller_covered and best_ratio >= 0.88:
            covered_matches.append((table_key, best_ratio, best_overlap, resolved_value))

    covered_match = _pick_best_scored_match(
        covered_matches,
        ratio_tolerance=0.02,
        overlap_tolerance=0.05,
    )
    if covered_match is not None:
        return covered_match

    scored_matches: List[Tuple[str, float, float, float]] = []
    for table_key, resolved_value in resolved_map.items():
        if resolved_value is None:
            continue
        best_ratio = 0.0
        best_overlap = 0.0
        for candidate, candidate_signature in candidate_signatures.items():
            ratio = SequenceMatcher(None, candidate, table_key).ratio()
            overlap = token_overlap_ratio(candidate_signature, comparison_name_signature(table_key))
            if ratio > best_ratio or (abs(ratio - best_ratio) < 1e-9 and overlap > best_overlap):
                best_ratio = ratio
                best_overlap = overlap
        if best_ratio >= min_ratio and best_overlap >= 0.75:
            scored_matches.append((table_key, best_ratio, best_overlap, resolved_value))

    return _pick_best_scored_match(
        scored_matches,
        ratio_tolerance=0.03,
        overlap_tolerance=0.25,
    )


def match_comparison_value(
    value_map: Dict[str, Union[Optional[float], List[Optional[float]]]],
    candidates: List[str],
    min_ratio: float = 0.9,
    excluded_keys: Optional[Set[str]] = None,
) -> Optional[float]:
    """Совместимый интерфейс сопоставления comparison-значения без возврата ключа-источника."""
    matched_entry = match_comparison_entry(
        value_map,
        candidates,
        min_ratio=min_ratio,
        excluded_keys=excluded_keys,
    )
    return matched_entry[1] if matched_entry is not None else None


def mo_comparison_candidates(mo: dict) -> List[str]:
    """Набор кандидатур имени МО для сопоставления со строками сравнительных таблиц."""
    return unique_nonempty_texts(
        variant
        for source_value in [
            mo.get("name", ""),
            readable_mo_sheet_prefix(mo.get("name", "")),
        ]
        for variant in build_name_match_variants(source_value)
    )


def settlement_comparison_candidates(name: str) -> List[str]:
    """Набор кандидатур имени населённого пункта."""
    return build_name_match_variants(name)


def apply_comparison_columns_to_rows(
    mo: dict,
    metrics: List[dict],
    rows: List[dict],
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]],
    base_year: Optional[int] = None,
    report_year: Optional[int] = None,
) -> None:
    """Добавление дополнительных сравнительных значений в строки раздела."""
    if not comparison_columns_by_metric:
        return

    mo_candidates = mo_comparison_candidates(mo)
    detail_rows = [row for row in rows if row.get("row_kind") in {"detail", "detail_reference_only"}]

    for metric_idx, metric in enumerate(metrics):
        metric_storage_key = f"m{metric_idx}"
        metric_key = metric_to_ref_key(metric)
        comparison_columns = comparison_columns_by_metric.get(metric_key, [])

        if not comparison_columns:
            continue

        normal_columns = [
            column for column in comparison_columns
            if not str(column.id).startswith(MO_COMPARISON_DIFF_PREFIX)
        ]

        mo_diff_columns = {
            str(column.id).replace(MO_COMPARISON_DIFF_PREFIX, "", 1): column
            for column in comparison_columns
            if str(column.id).startswith(MO_COMPARISON_DIFF_PREFIX)
        }

        for comparison_column in normal_columns:
            value_buckets = build_comparison_value_buckets(comparison_column)
            used_row_keys: Set[str] = set()

            total_value: Optional[float] = None
            if comparison_scope_allows_total_match(comparison_column.scope):
                total_match = match_comparison_entry(value_buckets, mo_candidates)
                if total_match is not None:
                    total_row_key, total_value = total_match
                    used_row_keys.add(total_row_key)

            detail_values_by_row_id: Dict[int, object] = {}
            detail_exists_by_row_id: Dict[int, bool] = {}
            detail_sum = 0.0
            detail_found = False

            for row in detail_rows:
                if not comparison_scope_allows_detail_match(comparison_column.scope):
                    detail_values_by_row_id[id(row)] = MISSING_MARKER
                    detail_exists_by_row_id[id(row)] = False
                    continue

                matched_entry = match_comparison_entry(
                    value_buckets,
                    settlement_comparison_candidates(row.get("name", "")),
                    excluded_keys=used_row_keys,
                )

                if matched_entry is None:
                    detail_values_by_row_id[id(row)] = MISSING_MARKER
                    detail_exists_by_row_id[id(row)] = False
                    continue

                matched_row_key, matched_value = matched_entry
                used_row_keys.add(matched_row_key)
                rounded_value = round(float(matched_value), 4)
                detail_values_by_row_id[id(row)] = rounded_value
                detail_exists_by_row_id[id(row)] = True
                detail_sum += rounded_value
                detail_found = True

            paired_diff_column = mo_diff_columns.get(comparison_column.id)

            for row in rows:
                metric_triplet_data = row["metrics"][metric_storage_key]
                row_kind = row.get("row_kind")

                if row_kind == "total":
                    comparison_value = round(float(total_value), 4) if total_value is not None else MISSING_MARKER
                    comparison_exists = total_value is not None

                elif row_kind in {"detail", "detail_reference_only"}:
                    comparison_value = detail_values_by_row_id.get(id(row), MISSING_MARKER)
                    comparison_exists = detail_exists_by_row_id.get(id(row), False)

                elif row_kind == "detail_total":
                    comparison_value = round(detail_sum, 4) if detail_found else MISSING_MARKER
                    comparison_exists = detail_found

                else:
                    comparison_value = MISSING_MARKER
                    comparison_exists = False

                metric_triplet_data[comparison_column.id] = comparison_value
                metric_triplet_data[f"_{comparison_column.id}_exists"] = comparison_exists

                if paired_diff_column is not None:
                    diff_value = MISSING_MARKER

                    if comparison_exists and isinstance(comparison_value, (int, float)):
                        if comparison_column.year == base_year:
                            mo_value = metric_triplet_data.get("base")
                        elif comparison_column.year == report_year:
                            mo_value = metric_triplet_data.get("report")
                        else:
                            mo_value = MISSING_MARKER

                        if isinstance(mo_value, (int, float)):
                            diff_value = normalize_number(float(comparison_value) - float(mo_value))

                    metric_triplet_data[paired_diff_column.id] = diff_value
                    metric_triplet_data[f"_{paired_diff_column.id}_exists"] = diff_value != MISSING_MARKER


def sort_code_values(values: Iterable[object]) -> List[str]:
    """Стабильная сортировка кодов: числовые по возрастанию, затем прочие."""
    codes = {clean_code(value) for value in values if clean_code(value)}
    return sorted(codes, key=lambda x: (not x.isdigit(), int(x) if x.isdigit() else x))


def extract_mo_type_codes(base_df: pd.DataFrame, report_df: pd.DataFrame) -> List[str]:
    """Получение всех официальных кодов типов МО из загруженных ПБД."""
    return sort_code_values(pd.concat([base_df["mo_type"], report_df["mo_type"]], ignore_index=True))


def mo_type_row_title(type_code: str) -> str:
    """Заголовок строки по официальному коду типа МО."""
    code = clean_code(type_code)
    if code not in OFFICIAL_MO_TYPE_NAMES:
        raise ValueError(
            f"Недопустимый код типа МО для строгого отчёта: {code or 'пусто'}. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}."
        )
    return f"В том числе тип {code} ({OFFICIAL_MO_TYPE_NAMES[code]})"


def mo_type_sum_row_title(type_codes: List[str]) -> str:
    """Заголовок строки суммы по официальным типам МО."""
    clean_codes = [clean_code(code) for code in type_codes if clean_code(code)]
    if clean_codes == OFFICIAL_MO_TYPE_CODES:
        return "Сумма по типам 15 и 20"
    if not clean_codes:
        return "Сумма по типам муниципальных образований"
    return "Сумма по типам " + " и ".join(clean_codes)


def normalize_header_key(value: object) -> str:
    """Нормализация заголовка колонки для безопаского сопоставления без fuzzy-угадывания."""
    text = normalize_text(value).lower().replace("ё", "е")
    text = re.sub(r"[_\-–—/:;,.()\[\]\n\r\t]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _format_column_candidates(columns: Iterable[object], limit: int = 12) -> str:
    """Компактный список колонок для диагностических сообщений."""
    prepared = [normalize_text(column) for column in columns if normalize_text(column)]
    if not prepared:
        return "—"
    if len(prepared) <= limit:
        return "; ".join(prepared)
    return "; ".join(prepared[:limit]) + f" ... (+{len(prepared) - limit})"


def find_column(
    df: pd.DataFrame,
    names: Iterable[str],
    *,
    field_label: str = "",
    required: bool = False,
) -> Optional[str]:
    """Поиск колонки по безопасным вариантам названия с диагностикой неоднозначности."""
    columns = list(df.columns)
    normalized_map: Dict[str, List[str]] = OrderedDict()
    compact_map: Dict[str, List[str]] = OrderedDict()
    token_map: Dict[str, Set[str]] = OrderedDict()

    for column in columns:
        normalized = normalize_header_key(column)
        compact = normalized.replace(" ", "")
        normalized_map.setdefault(normalized, []).append(column)
        compact_map.setdefault(compact, []).append(column)
        token_map[column] = set(normalized.split()) if normalized else set()

    alias_keys = [normalize_header_key(name) for name in names if normalize_header_key(name)]
    alias_compacts = [key.replace(" ", "") for key in alias_keys if key]

    for alias_key in alias_keys:
        matched_columns = normalized_map.get(alias_key, [])
        if len(matched_columns) == 1:
            return matched_columns[0]
        if len(matched_columns) > 1:
            raise ValueError(
                f"Обнаружено несколько одинаково подходящих колонок для поля «{field_label or alias_key}»: "
                f"{_format_column_candidates(matched_columns)}"
            )

    for alias_compact in alias_compacts:
        matched_columns = compact_map.get(alias_compact, [])
        if len(matched_columns) == 1:
            return matched_columns[0]
        if len(matched_columns) > 1:
            raise ValueError(
                f"Обнаружено несколько одинаково подходящих колонок для поля «{field_label or alias_compact}»: "
                f"{_format_column_candidates(matched_columns)}"
            )

    token_candidates: List[str] = []
    for alias_key in alias_keys:
        alias_tokens = set(alias_key.split())
        if len(alias_tokens) < 2:
            continue
        matched_columns = [
            column for column, column_tokens in token_map.items()
            if alias_tokens.issubset(column_tokens)
        ]
        for column in matched_columns:
            if column not in token_candidates:
                token_candidates.append(column)

    if len(token_candidates) == 1:
        return token_candidates[0]
    if len(token_candidates) > 1:
        raise ValueError(
            f"Неоднозначное распознавание колонки для поля «{field_label or 'неизвестное поле'}». "
            f"Подошли варианты: {_format_column_candidates(token_candidates)}"
        )

    if required:
        raise ValueError(
            f"Не найдена обязательная колонка для поля «{field_label or 'неизвестное поле'}». "
            f"Ожидались варианты: {_format_column_candidates(names)}. "
            f"Доступные колонки: {_format_column_candidates(columns)}"
        )
    return None


# ============================================================
# Нормализация исходных таблиц
# ============================================================

def normalize_pbd_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """
    Приведение ПБД к единому набору полей.
    Это позволяет обрабатывать любые годы без жёсткой привязки.
    """
    df = raw_df.copy()

    col_indicator = find_column(
        df,
        ["Код показателя", "Показатель", "Код показателя формы"],
        field_label="Код показателя",
        required=True,
    )
    col_oktmo = find_column(
        df,
        ["ОКТМО", "Код ОКТМО"],
        field_label="ОКТМО",
        required=True,
    )
    col_okpo = find_column(
        df,
        ["ОКПО объекта", "ОКПО", "Код ОКПО объекта"],
        field_label="ОКПО объекта",
        required=True,
    )
    col_year = find_column(
        df,
        ["Год отчетного периода", "Год отчётного периода", "Отчетный год", "Отчётный год"],
        field_label="Год отчетного периода",
        required=True,
    )
    col_value = find_column(
        df,
        ["На конец отчетного года", "На конец отчётного года", "Значение на конец отчетного года"],
        field_label="На конец отчетного года",
        required=True,
    )
    col_okpd2 = find_column(df, ["ОКПД2", "Код ОКПД2"], field_label="ОКПД2")
    col_sport = find_column(df, ["Спортивные сооружения", "Виды спортивных сооружений"], field_label="Спортивные сооружения")
    col_type_mo = find_column(
        df,
        ["Типы муниципального образования", "Тип муниципального образования"],
        field_label="Типы муниципального образования",
    )
    col_water_type = find_column(df, ["Типы водопроводной сети", "Тип водопроводной сети"], field_label="Типы водопроводной сети")
    col_mostep = find_column(
        df,
        ["Мощность источников теплоснабжения", "Мощность источника теплоснабжения"],
        field_label="Мощность источников теплоснабжения",
    )
    col_kanal = find_column(df, ["Канализационные сооружения", "Тип канализационных сооружений"], field_label="Канализационные сооружения")
    col_social = find_column(
        df,
        ["Тип организаций социальной сферы и науки", "Тип организации социальной сферы и науки"],
        field_label="Тип организаций социальной сферы и науки",
    )
    col_name = find_column(
        df,
        ["ЮЛ: Полное наименование объекта", "Полное наименование объекта", "Наименование объекта"],
        field_label="Полное наименование объекта",
    )

    out = pd.DataFrame(
        {
            "indicator_raw": df[col_indicator] if col_indicator else None,
            "oktmo": df[col_oktmo] if col_oktmo else None,
            "okpo": df[col_okpo] if col_okpo else None,
            "year": df[col_year] if col_year else None,
            "value": df[col_value] if col_value else None,
            "okpd2": df[col_okpd2] if col_okpd2 else None,
            "sport": df[col_sport] if col_sport else None,
            "mo_type": df[col_type_mo] if col_type_mo else None,
            "water_type": df[col_water_type] if col_water_type else None,
            "mostep": df[col_mostep] if col_mostep else None,
            "kanal": df[col_kanal] if col_kanal else None,
            "social_org_type": df[col_social] if col_social else None,
            "org_name": df[col_name] if col_name else None,
        }
    )

    # Важно: сохраняем полный код показателя как есть.
    # Дополнительно строим indicator_family только для тех случаев,
    # когда варианты _1 / _2 являются техническими модификациями одного показателя.
    out["indicator_raw"] = out["indicator_raw"].map(normalize_text)
    out["indicator_family"] = out["indicator_raw"].str.replace(r"_(1|2)$", "", regex=True)
    out["indicator_scope_suffix"] = out["indicator_raw"].str.extract(r"_(1|2)$", expand=False).fillna("")
    out["indicator_scope"] = out["indicator_scope_suffix"].map({"1": "mo", "2": "detail"}).fillna("mo")
    out["indicator"] = out["indicator_family"]
    out["oktmo"] = out["oktmo"].map(lambda x: clean_code(x, 11))
    out["okpo"] = out["okpo"].map(lambda x: clean_code(x, OKPO_WIDTH))
    out["district_code"] = out["oktmo"].str[2:5]
    out["year"] = pd.to_numeric(out["year"], errors="coerce")
    out["value"] = pd.to_numeric(out["value"], errors="coerce")

    for col in ["okpd2", "sport", "mo_type", "water_type", "mostep", "kanal", "social_org_type"]:
        out[col] = out[col].map(clean_code)

    out = out[out["indicator"] != ""].copy()
    out = out[out["oktmo"] != ""].copy()
    return out


def normalize_mo_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Нормализация справочника муниципальных образований."""
    df = raw_df.copy()
    col_okpo = find_column(df, ["окпо"])
    col_oktmo = find_column(df, ["октмо"])
    col_name = find_column(df, ["наименование МО"])
    col_type = find_column(df, ["тип поселения"])
    col_district = find_column(df, ["код района"])

    out = pd.DataFrame(
        {
            "okpo": df[col_okpo] if col_okpo else None,
            "oktmo": df[col_oktmo] if col_oktmo else None,
            "name": df[col_name] if col_name else None,
            "type_settlement": df[col_type] if col_type else None,
            "district_code": df[col_district] if col_district else None,
        }
    )

    out["okpo"] = out["okpo"].map(lambda x: clean_code(x, OKPO_WIDTH))
    out["oktmo"] = out["oktmo"].map(lambda x: clean_code(x, 11))
    out["name"] = out["name"].map(normalize_text)
    out["type_settlement"] = out["type_settlement"].map(normalize_text)
    out["district_code"] = out["district_code"].map(clean_code)

    out = out[(out["okpo"] != "") & (out["name"] != "")].copy()
    out["display"] = out["name"] + " [ОКПО: " + out["okpo"] + "]"
    return out.sort_values("display").reset_index(drop=True)


def normalize_oktmo3_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Нормализация справочника ОКТМО / населенных пунктов."""
    df = raw_df.copy()
    cols = list(df.columns)
    while len(cols) < 8:
        df[f"__blank_{len(cols)}"] = None
        cols = list(df.columns)

    col_prefix = cols[1]
    col_oktmo = cols[2]
    col_seq = cols[3]
    col_name = cols[4]

    out = pd.DataFrame(
        {
            "prefix6": df[col_prefix],
            "oktmo": df[col_oktmo],
            "seq": df[col_seq],
            "name": df[col_name],
        }
    )

    out["prefix6"] = out["prefix6"].map(lambda x: clean_code(x, 6))
    out["oktmo"] = out["oktmo"].map(lambda x: clean_code(x, 11))
    out["seq"] = pd.to_numeric(out["seq"], errors="coerce").fillna(0).astype(int)
    out["name"] = out["name"].map(normalize_text)

    out = out[(out["prefix6"] != "") & (out["oktmo"] != "") & (out["name"] != "")].copy()
    return out.sort_values(["prefix6", "seq", "oktmo"]).reset_index(drop=True)


def normalize_sopr_dataframe(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Нормализация файла сопряжений для строгого аудита Раздела 4."""
    df = raw_df.copy()
    cols = list(df.columns)
    while len(cols) < 8:
        df[f"__blank_{len(cols)}"] = None
        cols = list(df.columns)

    col_mo_oktmo = cols[7]
    col_settlement_oktmo = cols[3]
    col_line = cols[4]
    col_value = cols[6]

    out = pd.DataFrame(
        {
            "mo_oktmo": df[col_mo_oktmo],
            "settlement_oktmo": df[col_settlement_oktmo],
            "line_no": df[col_line],
            "value": df[col_value],
        }
    )
    out["mo_oktmo"] = out["mo_oktmo"].map(lambda x: clean_code(x, 11))
    out["settlement_oktmo"] = out["settlement_oktmo"].map(lambda x: clean_code(x, 11))
    out["line_no"] = pd.to_numeric(out["line_no"], errors="coerce")
    out["value"] = pd.to_numeric(out["value"], errors="coerce")
    out = out[(out["mo_oktmo"] != "") & out["line_no"].notna()].copy()
    out = out[out["value"].map(value_is_present)].copy()
    return out


class SoprAggregator:
    """Агрегатор данных из сопр.xlsx для строгого аудита Раздела 4."""

    def __init__(self, df: pd.DataFrame):
        self.total_map: Dict[Tuple[str, int], float] = {}
        self.detail_map: Dict[Tuple[str, str, int], float] = {}

        grouped_total = grouped_sum_preserve_missing(df, ["mo_oktmo", "line_no"])
        for _, row in grouped_total.iterrows():
            self.total_map[(row["mo_oktmo"], int(row["line_no"]))] = float(row["value"])

        grouped_detail = grouped_sum_preserve_missing(df, ["mo_oktmo", "settlement_oktmo", "line_no"])
        for _, row in grouped_detail.iterrows():
            self.detail_map[(row["mo_oktmo"], row["settlement_oktmo"], int(row["line_no"]))] = float(row["value"])

    def total(self, mo_oktmo: str, line_no: int) -> float:
        return self.total_map.get((clean_code(mo_oktmo, 11), int(line_no)), 0.0)

    def detail(self, mo_oktmo: str, settlement_oktmo: str, line_no: int) -> float:
        return self.detail_map.get((clean_code(mo_oktmo, 11), clean_code(settlement_oktmo, 11), int(line_no)), 0.0)

    def total_exists(self, mo_oktmo: str, line_no: int) -> bool:
        return (clean_code(mo_oktmo, 11), int(line_no)) in self.total_map

    def detail_exists(self, mo_oktmo: str, settlement_oktmo: str, line_no: int) -> bool:
        return (
            clean_code(mo_oktmo, 11),
            clean_code(settlement_oktmo, 11),
            int(line_no),
        ) in self.detail_map


def validate_indicator_families(df: pd.DataFrame, label: str) -> None:
    """
    Строгая проверка: один и тот же indicator_family не должен смешивать
    несколько raw-кодов на одном и том же уровне агрегации.
    Иначе свёртка _1/_2 была бы методологически неоднозначной.
    """
    group_cols = [
        "indicator_family",
        "oktmo",
        "okpd2",
        "sport",
        "water_type",
        "mostep",
        "kanal",
        "social_org_type",
        "mo_type",
    ]
    grouped = (
        df.groupby(group_cols, dropna=False)["indicator_raw"]
        .nunique()
        .reset_index(name="variant_count")
    )
    bad = grouped[grouped["variant_count"] > 1].copy()
    if bad.empty:
        return

    sample = bad.head(10).to_dict("records")
    raise ValueError(
        f"{label}: обнаружены неоднозначные indicator_family, в которых на одном и том же уровне "
        f"агрегации присутствуют разные raw-коды (_1/_2). Автоматически сворачивать такие данные нельзя. "
        f"Примеры: {sample}"
    )


def validate_mo_reference_dataframe(mo_df: pd.DataFrame) -> None:
    """Строгая валидация справочника МО."""
    required_fields = ["okpo", "oktmo", "name", "type_settlement", "district_code"]
    missing = mo_df[mo_df[required_fields].eq("").any(axis=1)].copy()
    if not missing.empty:
        sample = missing[required_fields].head(10).to_dict("records")
        raise ValueError(
            "МО.xlsx: обнаружены строки с пустыми обязательными полями "
            "okpo/oktmo/name/type_settlement/district_code. "
            f"Примеры: {sample}"
        )

    dup_okpo = mo_df[mo_df.duplicated("okpo", keep=False)].copy()
    if not dup_okpo.empty:
        sample = dup_okpo[["okpo", "oktmo", "name"]].head(10).to_dict("records")
        raise ValueError(f"МО.xlsx: обнаружены дубли ОКПО. Примеры: {sample}")

    dup_oktmo = mo_df[mo_df.duplicated("oktmo", keep=False)].copy()
    if not dup_oktmo.empty:
        sample = dup_oktmo[["oktmo", "okpo", "name"]].head(10).to_dict("records")
        raise ValueError(f"МО.xlsx: обнаружены дубли ОКТМО МО. Примеры: {sample}")

    dup_district = mo_df[mo_df.duplicated("district_code", keep=False)].copy()
    if not dup_district.empty:
        sample = dup_district[["district_code", "oktmo", "okpo", "name"]].head(10).to_dict("records")
        raise ValueError(f"МО.xlsx: обнаружены дубли кодов района. Примеры: {sample}")

    unexpected_types = sorted({code for code in mo_df["type_settlement"] if code not in OFFICIAL_MO_TYPE_CODES})
    if unexpected_types:
        raise ValueError(
            "МО.xlsx: обнаружены недопустимые коды типов МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}; найдено: {', '.join(unexpected_types)}"
        )


def validate_oktmo3_reference_dataframe(oktmo3_df: pd.DataFrame) -> None:
    """Строгая валидация справочника населённых пунктов для Раздела 1."""
    dup_oktmo = oktmo3_df[oktmo3_df.duplicated("oktmo", keep=False)].copy()
    if not dup_oktmo.empty:
        sample = dup_oktmo[["oktmo", "prefix6", "seq", "name"]].head(10).to_dict("records")
        raise ValueError(f"октмо3.xlsx: обнаружены дубли ОКТМО населённых пунктов. Примеры: {sample}")


def validate_available_mo_types(base_df: pd.DataFrame, report_df: pd.DataFrame) -> List[str]:
    """Проверка наличия официальных кодов типов МО в загруженных ПБД."""
    mo_type_codes = extract_mo_type_codes(base_df, report_df)
    if not mo_type_codes:
        raise ValueError(
            "В официальном разрезе «Типы муниципального образования» загруженных ПБД отсутствуют значения. "
            "Невозможно построить строки по типам МО без реальных кодов из ПБД. Генерация отчёта остановлена."
        )

    unexpected = [code for code in mo_type_codes if code not in OFFICIAL_MO_TYPE_CODES]
    if unexpected:
        raise ValueError(
            "Для строгого отчёта допустимы только официальные типы МО 15 и 20. "
            f"В ПБД обнаружены посторонние коды: {', '.join(unexpected)}"
        )

    missing = [code for code in OFFICIAL_MO_TYPE_CODES if code not in mo_type_codes]
    if missing:
        raise ValueError(
            "Для строгого отчёта Раздела 1 в ПБД должны присутствовать оба официальных типа МО: 15 и 20. "
            f"Отсутствуют: {', '.join(missing)}"
        )

    return OFFICIAL_MO_TYPE_CODES.copy()


def validate_pbd_methodology(base_df: pd.DataFrame, report_df: pd.DataFrame) -> Tuple[List[str], List[str]]:
    """Комплексная строгая валидация ПБД перед расчётом отчёта."""
    validate_indicator_families(base_df, "Базовый год")
    validate_indicator_families(report_df, "Отчётный год")
    validate_section1_raw_topology(base_df, "Базовый год")
    validate_section1_raw_topology(report_df, "Отчётный год")
    warnings: List[str] = []
    warnings.extend(validate_section2_raw_topology(base_df, "Базовый год"))
    warnings.extend(validate_section2_raw_topology(report_df, "Отчётный год"))
    warnings.extend(validate_section3_raw_topology(base_df, "Базовый год"))
    warnings.extend(validate_section3_raw_topology(report_df, "Отчётный год"))
    warnings.extend(validate_section4_raw_topology(base_df, "Базовый год"))
    warnings.extend(validate_section4_raw_topology(report_df, "Отчётный год"))
    warnings.extend(validate_section5_raw_topology(base_df, "Базовый год"))
    warnings.extend(validate_section5_raw_topology(report_df, "Отчётный год"))
    warnings.extend(validate_section6_raw_topology(base_df, "Базовый год"))
    warnings.extend(validate_section6_raw_topology(report_df, "Отчётный год"))
    return validate_available_mo_types(base_df, report_df), warnings


# ============================================================
# Агрегаторы ПБД
# ============================================================

class PBDAggregator:
    """Предагрегатор значений ПБД по нужным разрезам."""

    def __init__(self, df: pd.DataFrame):
        self.df = df.copy()
        self.mo_level_df = self.df[self.df["indicator_scope"] == "mo"].copy()
        self.raw_total_map = self._build_map(["indicator_raw", "oktmo"])
        self.raw_oktmo_type_map = self._build_map(["indicator_raw", "oktmo", "mo_type"], source_df=self.mo_level_df)
        self.total_map = self._build_map(["indicator", "oktmo"])
        self.okpd2_map = self._build_map(["indicator", "oktmo", "okpd2"])
        self.sport_map = self._build_map(["indicator", "oktmo", "sport"])
        self.water_map = self._build_map(["indicator", "oktmo", "water_type"])
        self.mostep_map = self._build_map(["indicator", "oktmo", "mostep"])
        self.kanal_map = self._build_map(["indicator", "oktmo", "kanal"])
        self.social_map = self._build_map(["indicator", "oktmo", "social_org_type"])
        self.raw_mo_type_map = self._build_map(["indicator_raw", "district_code", "mo_type"], source_df=self.mo_level_df)
        self.mo_type_map = self._build_map(["indicator", "district_code", "mo_type"], source_df=self.mo_level_df)
        self.mo_type_okpd2_map = self._build_map(["indicator", "district_code", "mo_type", "okpd2"], source_df=self.mo_level_df)
        self.mo_type_sport_map = self._build_map(["indicator", "district_code", "mo_type", "sport"], source_df=self.mo_level_df)
        self.mo_type_water_map = self._build_map(["indicator", "district_code", "mo_type", "water_type"], source_df=self.mo_level_df)
        self.mo_type_mostep_map = self._build_map(["indicator", "district_code", "mo_type", "mostep"], source_df=self.mo_level_df)
        self.mo_type_kanal_map = self._build_map(["indicator", "district_code", "mo_type", "kanal"], source_df=self.mo_level_df)
        self.mo_type_social_map = self._build_map(["indicator", "district_code", "mo_type", "social_org_type"], source_df=self.mo_level_df)

    def _build_map(self, keys: List[str], source_df: Optional[pd.DataFrame] = None) -> Dict[Tuple[str, ...], float]:
        working_df = self.df if source_df is None else source_df
        grouped = grouped_sum_preserve_missing(working_df, keys)
        result: Dict[Tuple[str, ...], float] = {}
        for _, row in grouped.iterrows():
            key = tuple(clean_code(row[col]) for col in keys)
            result[key] = float(row["value"])
        return result

    def raw_metric_value(self, oktmo: str, indicator_raw: str) -> float:
        oktmo = clean_code(oktmo, 11)
        indicator_raw = normalize_text(indicator_raw)
        return self.raw_total_map.get((indicator_raw, oktmo), 0.0)

    def raw_metric_exists(self, oktmo: str, indicator_raw: str) -> bool:
        oktmo = clean_code(oktmo, 11)
        indicator_raw = normalize_text(indicator_raw)
        return (indicator_raw, oktmo) in self.raw_total_map

    def raw_district_type_value(self, district_code: str, type_code: str, indicator_raw: str) -> float:
        district_code = clean_code(district_code)
        type_code = clean_code(type_code)
        indicator_raw = normalize_text(indicator_raw)
        return self.raw_mo_type_map.get((indicator_raw, district_code, type_code), 0.0)

    def raw_mo_type_value(self, oktmo: str, type_code: str, indicator_raw: str) -> float:
        oktmo = clean_code(oktmo, 11)
        type_code = clean_code(type_code)
        indicator_raw = normalize_text(indicator_raw)
        return self.raw_oktmo_type_map.get((indicator_raw, oktmo, type_code), 0.0)

    def metric_value(
        self,
        oktmo: str,
        indicator: str,
        dim_field: Optional[str] = None,
        dim_value: Optional[str] = None,
    ) -> float:
        oktmo = clean_code(oktmo, 11)
        indicator = normalize_text(indicator)
        dim_value = clean_code(dim_value)

        if dim_field is None:
            return self.total_map.get((indicator, oktmo), 0.0)
        if dim_field == "okpd2":
            return self.okpd2_map.get((indicator, oktmo, dim_value), 0.0)
        if dim_field == "sport":
            return self.sport_map.get((indicator, oktmo, dim_value), 0.0)
        if dim_field == "water_type":
            return self.water_map.get((indicator, oktmo, dim_value), 0.0)
        if dim_field == "mostep":
            return self.mostep_map.get((indicator, oktmo, dim_value), 0.0)
        if dim_field == "kanal":
            return self.kanal_map.get((indicator, oktmo, dim_value), 0.0)
        if dim_field == "social_org_type":
            return self.social_map.get((indicator, oktmo, dim_value), 0.0)
        return 0.0

    def metric_exists(
        self,
        oktmo: str,
        indicator: str,
        dim_field: Optional[str] = None,
        dim_value: Optional[str] = None,
    ) -> bool:
        oktmo = clean_code(oktmo, 11)
        indicator = normalize_text(indicator)
        dim_value = clean_code(dim_value)

        if dim_field is None:
            return (indicator, oktmo) in self.total_map
        if dim_field == "okpd2":
            return (indicator, oktmo, dim_value) in self.okpd2_map
        if dim_field == "sport":
            return (indicator, oktmo, dim_value) in self.sport_map
        if dim_field == "water_type":
            return (indicator, oktmo, dim_value) in self.water_map
        if dim_field == "mostep":
            return (indicator, oktmo, dim_value) in self.mostep_map
        if dim_field == "kanal":
            return (indicator, oktmo, dim_value) in self.kanal_map
        if dim_field == "social_org_type":
            return (indicator, oktmo, dim_value) in self.social_map
        return False

    def district_type_value(
        self,
        district_code: str,
        type_code: str,
        indicator: str,
        dim_field: Optional[str] = None,
        dim_value: Optional[str] = None,
    ) -> float:
        indicator = normalize_text(indicator)
        district_code = clean_code(district_code)
        type_code = clean_code(type_code)
        dim_value = clean_code(dim_value)

        if dim_field is None:
            return self.mo_type_map.get((indicator, district_code, type_code), 0.0)
        if dim_field == "okpd2":
            return self.mo_type_okpd2_map.get((indicator, district_code, type_code, dim_value), 0.0)
        if dim_field == "sport":
            return self.mo_type_sport_map.get((indicator, district_code, type_code, dim_value), 0.0)
        if dim_field == "water_type":
            return self.mo_type_water_map.get((indicator, district_code, type_code, dim_value), 0.0)
        if dim_field == "mostep":
            return self.mo_type_mostep_map.get((indicator, district_code, type_code, dim_value), 0.0)
        if dim_field == "kanal":
            return self.mo_type_kanal_map.get((indicator, district_code, type_code, dim_value), 0.0)
        if dim_field == "social_org_type":
            return self.mo_type_social_map.get((indicator, district_code, type_code, dim_value), 0.0)
        return 0.0


# ============================================================
# Построение списка населённых пунктов
# ============================================================

def build_settlement_items(oktmo3_df: pd.DataFrame, mo_oktmo: str) -> List[SettlementItem]:
    """Получение детального списка населённых пунктов для выбранного МО."""
    prefix6 = clean_code(mo_oktmo, 11)[2:8]
    subset = oktmo3_df[oktmo3_df["prefix6"] == prefix6].copy()
    subset = subset[~subset["name"].str.contains("Населенные пункты, входящие", case=False, na=False)].copy()
    subset = subset[subset["seq"] > 1].copy()

    items = [
        SettlementItem(name=row["name"], oktmo=row["oktmo"], seq=int(row["seq"]))
        for _, row in subset.iterrows()
    ]
    return items


def build_section1_reference_settlements(oktmo3_df: pd.DataFrame, mo_oktmo: str) -> List[SettlementItem]:
    """
    Единый справочный перечень населённых пунктов для Раздела 1.

    В отличие от общего списка для других разделов, здесь сохраняются все
    официальные НП из oktmo3.xlsx, кроме служебной заголовочной строки.
    """
    prefix6 = clean_code(mo_oktmo, 11)[2:8]
    subset = oktmo3_df[oktmo3_df["prefix6"] == prefix6].copy()
    subset = subset[~subset["name"].str.contains("Населенные пункты, входящие", case=False, na=False)].copy()
    subset = subset.sort_values(["seq", "oktmo"]).reset_index(drop=True)

    return [
        SettlementItem(name=row["name"], oktmo=row["oktmo"], seq=int(row["seq"]))
        for _, row in subset.iterrows()
    ]


def metric_triplet(base_value: float, report_value: float) -> Dict[str, float]:
    """Тройка значений: базовый, отчетный, отклонение."""
    return {
        "base": normalize_number(base_value),
        "report": normalize_number(report_value),
        "diff": normalize_number(report_value - base_value),
        "_base_exists": True,
        "_report_exists": True,
        "_diff_exists": True,
    }


def placeholder_triplet(marker: str = "х") -> Dict[str, object]:
    """Маркер для строк, где официальная детализация в данных отсутствует."""
    return {
        "base": marker,
        "report": marker,
        "diff": marker,
        "_base_exists": False,
        "_report_exists": False,
        "_diff_exists": False,
    }


def force_triplet_missing(triplet: Dict[str, object], marker: str = MISSING_MARKER) -> Dict[str, object]:
    """Принудительно переводит тройку в состояние полного отсутствия/неприменимости."""
    triplet["base"] = marker
    triplet["report"] = marker
    triplet["diff"] = marker
    triplet["_base_exists"] = False
    triplet["_report_exists"] = False
    triplet["_diff_exists"] = False
    for key in list(triplet.keys()):
        if key.startswith("cmp_"):
            triplet[key] = marker
        elif key.startswith("_cmp_") and key.endswith("_exists"):
            triplet[key] = False
    return triplet


def control_triplet(minuend: Dict[str, object], subtrahend: Dict[str, object], marker: str = "х") -> Dict[str, object]:
    """Контрольная тройка: minuend - subtrahend только для числовых значений."""
    if not all(isinstance(minuend.get(key), (int, float)) for key in ["base", "report"]):
        return placeholder_triplet(marker)
    if not all(isinstance(subtrahend.get(key), (int, float)) for key in ["base", "report"]):
        return placeholder_triplet(marker)

    base_value = round(float(minuend["base"]) - float(subtrahend["base"]), 4)
    report_value = round(float(minuend["report"]) - float(subtrahend["report"]), 4)
    return metric_triplet(base_value, report_value)


def section3_metric_dim_key(metric: dict) -> str:
    """Ключ измерения для метрики Раздела 3."""
    if metric.get("dim_field") in {"sport", "social_org_type"}:
        return clean_code(metric.get("dim_value"))
    return ""


def prepare_section3_dim_keys(df: pd.DataFrame) -> pd.DataFrame:
    """Добавление унифицированного ключа разреза для raw-строк Раздела 3."""
    out = df.copy()
    out["dim_key"] = ""
    sport_mask = out["indicator"].isin(SECTION_3_SPORT_INDICATOR_CODES)
    social_mask = out["indicator"].isin(SECTION_3_SOCIAL_INDICATOR_CODES)
    out.loc[sport_mask, "dim_key"] = out.loc[sport_mask, "sport"]
    out.loc[social_mask, "dim_key"] = out.loc[social_mask, "social_org_type"]
    out["dim_key"] = out["dim_key"].map(clean_code)
    return out


def validate_section3_raw_topology(df: pd.DataFrame, label: str) -> List[str]:
    """Строгая валидация raw-структуры Раздела 3: _1 только МО, _2 только НП."""
    warnings: List[str] = []
    subset = df[df["indicator"].isin(SECTION_3_INDICATOR_SET)].copy()
    if subset.empty:
        return warnings

    expected_raw_codes = SECTION_3_RAW_TOTAL_CODES | SECTION_3_RAW_DETAIL_CODES
    unexpected_raw_codes = sorted({code for code in subset["indicator_raw"] if code not in expected_raw_codes})
    if unexpected_raw_codes:
        raise ValueError(
            f"{label}: в Разделе 3 обнаружены неожиданные raw-коды показателей. "
            f"Ожидались только _1/_2 для {', '.join(SECTION_3_INDICATOR_CODES)}; найдено: {', '.join(unexpected_raw_codes)}"
        )

    bad_total = subset[
        subset["indicator_raw"].isin(SECTION_3_RAW_TOTAL_CODES)
        & ~subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_total.empty:
        sample = bad_total[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 raw _1 обнаружен не на уровне МО. Примеры: {sample}"
        )

    bad_detail = subset[
        subset["indicator_raw"].isin(SECTION_3_RAW_DETAIL_CODES)
        & subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_detail.empty:
        sample = bad_detail[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 raw _2 обнаружен не на уровне населённого пункта. Примеры: {sample}"
        )

    bad_total_missing_type = subset[
        subset["indicator_raw"].isin(SECTION_3_RAW_TOTAL_CODES)
        & (subset["mo_type"] == "")
    ].copy()
    if not bad_total_missing_type.empty:
        sample = bad_total_missing_type[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 raw _1 содержит пустой тип МО. "
            "Для каждой raw _1-строки поле mo_type обязательно и должно содержать официальный код 15 или 20. "
            f"Примеры: {sample}"
        )

    bad_total_type = subset[
        subset["indicator_raw"].isin(SECTION_3_RAW_TOTAL_CODES)
        & (subset["mo_type"] != "")
        & ~subset["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
    ].copy()
    if not bad_total_type.empty:
        sample = bad_total_type[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 raw _1 содержит недопустимый тип МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    detail_with_mo_type = subset[
        subset["indicator_raw"].isin(SECTION_3_RAW_DETAIL_CODES)
        & (subset["mo_type"] != "")
    ].copy()
    if not detail_with_mo_type.empty:
        invalid_detail_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_detail_mo_type.empty:
            sample = invalid_detail_mo_type[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 3 raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        prepared = prepare_section3_dim_keys(detail_with_mo_type)
        detail_type_conflicts = (
            prepared.groupby(["indicator_raw", "oktmo", "dim_key"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 3 для одних и тех же raw _2-строк обнаружены разные коды типа МО. "
                "Такие данные неоднозначны и не могут быть автоматически интерпретированы. "
                f"Примеры: {sample}"
            )

        # Для Раздела 3 заполненный mo_type в raw _2 не мешает расчёту
        # детализации по населённым пунктам, поэтому отдельное
        # предупреждение пользователю не показываем.

    for dim_field in SECTION_3_FORBIDDEN_DIM_FIELDS:
        bad_dim = subset[subset[dim_field] != ""].copy()
        if not bad_dim.empty:
            sample = bad_dim[["indicator_raw", "oktmo", "sport", "social_org_type", dim_field]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 3 обнаружено заполнение постороннего разреза {dim_field}. "
                "Для Раздела 3 допустимы только sport, social_org_type и, для raw _1, тип МО. "
                f"Примеры: {sample}"
            )

    sport_subset = subset[subset["indicator"].isin(SECTION_3_SPORT_INDICATOR_CODES)].copy()
    missing_sport = sport_subset[sport_subset["sport"] == ""].copy()
    if not missing_sport.empty:
        sample = missing_sport[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 обнаружены строки спортивных показателей без обязательного разреза sport. Примеры: {sample}"
        )
    bad_sport = sport_subset[~sport_subset["sport"].isin(SECTION_3_ALLOWED_SPORT_VALUES)].copy()
    if not bad_sport.empty:
        sample = bad_sport[["indicator_raw", "oktmo", "sport", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 обнаружены строки с кодом sport вне официального шаблона. Примеры: {sample}"
        )
    sport_with_social = sport_subset[sport_subset["social_org_type"] != ""].copy()
    if not sport_with_social.empty:
        sample = sport_with_social[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 спортивные показатели содержат посторонний разрез social_org_type. Примеры: {sample}"
        )

    social_subset = subset[subset["indicator"].isin(SECTION_3_SOCIAL_INDICATOR_CODES)].copy()
    missing_social = social_subset[social_subset["social_org_type"] == ""].copy()
    if not missing_social.empty:
        sample = missing_social[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 обнаружены строки показателей спортшкол без обязательного разреза social_org_type. Примеры: {sample}"
        )
    bad_social = social_subset[~social_subset["social_org_type"].isin(SECTION_3_ALLOWED_SOCIAL_VALUES)].copy()
    if not bad_social.empty:
        sample = bad_social[["indicator_raw", "oktmo", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 обнаружены строки с social_org_type вне официального шаблона. Примеры: {sample}"
        )
    social_with_sport = social_subset[social_subset["sport"] != ""].copy()
    if not social_with_sport.empty:
        sample = social_with_sport[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 показатели спортшкол содержат посторонний разрез sport. Примеры: {sample}"
        )

    no_dim_subset = subset[subset["indicator"].isin(SECTION_3_NO_DIM_INDICATOR_CODES)].copy()
    bad_no_dim = no_dim_subset[(no_dim_subset["sport"] != "") | (no_dim_subset["social_org_type"] != "")].copy()
    if not bad_no_dim.empty:
        sample = bad_no_dim[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 3 показатель численности занимающихся не должен содержать разрезы sport/social_org_type. "
            f"Примеры: {sample}"
        )

    return warnings


def validate_section3_mo_source(df: pd.DataFrame, label: str, mo: dict) -> None:
    """Проверка raw _1-строк Раздела 3 для выбранного МО."""
    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])

    subset = df[
        df["indicator_raw"].isin(SECTION_3_RAW_TOTAL_CODES)
        & (df["oktmo"] == mo_oktmo)
    ].copy()
    if subset.empty:
        raise ValueError(
            f"{label}: в ПБД отсутствуют обязательные raw _1-строки Раздела 3 для МО {mo['name']} ({mo_oktmo}). "
            "Невозможно честно построить итоги раздела и строки по типам 15/20."
        )

    bad_okpo_rows = subset[subset["okpo"] != mo_okpo].copy()
    if not bad_okpo_rows.empty:
        sample = bad_okpo_rows[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: Раздел 3 для МО {mo['name']} содержит raw _1-строки с ОКПО, не совпадающим с МО.xlsx. "
            f"Ожидался {mo_okpo}. Примеры: {sample}"
        )

    bad_type_rows = subset[subset["mo_type"] != expected_type].copy()
    if not bad_type_rows.empty:
        sample = bad_type_rows[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: Раздел 3 для МО {mo['name']} содержит raw _1-строки с типом МО, не совпадающим с МО.xlsx. "
            f"Ожидался тип {expected_type}. Примеры: {sample}"
        )


def build_section3_total_maps(df: pd.DataFrame, mo_oktmo: str) -> Tuple[Dict[Tuple[str, str], float], Dict[Tuple[str, str, str], float]]:
    """Карты raw _1 для Раздела 3: итоги по МО и строки по типам 15/20."""
    subset = df[
        df["indicator_raw"].isin(SECTION_3_RAW_TOTAL_CODES)
        & (df["oktmo"] == clean_code(mo_oktmo, 11))
    ].copy()
    total_map: Dict[Tuple[str, str], float] = {}
    type_map: Dict[Tuple[str, str, str], float] = {}
    if subset.empty:
        return total_map, type_map

    subset = prepare_section3_dim_keys(subset)

    grouped_total = grouped_sum_preserve_missing(subset, ["indicator_raw", "dim_key"])
    for _, row in grouped_total.iterrows():
        total_map[(normalize_text(row["indicator_raw"]), clean_code(row["dim_key"]))] = float(row["value"])

    grouped_type = grouped_sum_preserve_missing(subset, ["indicator_raw", "mo_type", "dim_key"])
    for _, row in grouped_type.iterrows():
        type_map[
            (
                normalize_text(row["indicator_raw"]),
                clean_code(row["mo_type"]),
                clean_code(row["dim_key"]),
            )
        ] = float(row["value"])

    return total_map, type_map


def build_section3_detail_map(df: pd.DataFrame, mo_okpo: str) -> Dict[Tuple[str, str, str], float]:
    """Карта raw _2 Раздела 3 по точному ОКПО выбранного МО."""
    subset = df[
        df["indicator_raw"].isin(SECTION_3_RAW_DETAIL_CODES)
        & (df["okpo"] == clean_code(mo_okpo, OKPO_WIDTH))
    ].copy()
    detail_map: Dict[Tuple[str, str, str], float] = {}
    if subset.empty:
        return detail_map

    detail_with_mo_type = subset[subset["mo_type"] != ""].copy()
    if not detail_with_mo_type.empty:
        invalid_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_mo_type.empty:
            sample = invalid_mo_type[["indicator_raw", "oktmo", "sport", "social_org_type", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                "Раздел 3: raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        prepared_with_type = prepare_section3_dim_keys(detail_with_mo_type)
        detail_type_conflicts = (
            prepared_with_type.groupby(["oktmo", "indicator_raw", "dim_key"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                "Раздел 3: raw _2 содержит несколько разных кодов типа МО для одной и той же строки детализации. "
                f"Примеры: {sample}"
            )

    subset = prepare_section3_dim_keys(subset)
    grouped = grouped_sum_preserve_missing(subset, ["oktmo", "indicator_raw", "dim_key"])
    for _, row in grouped.iterrows():
        detail_map[
            (
                clean_code(row["oktmo"], 11),
                normalize_text(row["indicator_raw"]),
                clean_code(row["dim_key"]),
            )
        ] = float(row["value"])
    return detail_map


def build_section3_rows(
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
) -> List[dict]:
    """Строгое построение Раздела 3: raw _1 для итогов/типов, raw _2 для детализации."""
    validate_section3_mo_source(base_agg.df, "Базовый год", mo)
    validate_section3_mo_source(report_agg.df, "Отчётный год", mo)

    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])
    reference_items = build_section1_reference_settlements(oktmo3_df, mo_oktmo)
    reference_oktmos = {item.oktmo for item in reference_items}

    base_total_map, base_type_map = build_section3_total_maps(base_agg.df, mo_oktmo)
    report_total_map, report_type_map = build_section3_total_maps(report_agg.df, mo_oktmo)
    base_detail_map = build_section3_detail_map(base_agg.df, mo_okpo)
    report_detail_map = build_section3_detail_map(report_agg.df, mo_okpo)

    detail_keys = set(base_detail_map) | set(report_detail_map)
    matched_keys = {key for key in detail_keys if key[0] in reference_oktmos}
    unmatched_oktmos = sorted({key[0] for key in detail_keys if key[0] not in reference_oktmos})

    total_metrics: Dict[str, dict] = {}
    type_metrics_by_code: Dict[str, Dict[str, dict]] = {type_code: {} for type_code in OFFICIAL_MO_TYPE_CODES}
    type_sum_metrics: Dict[str, dict] = {}
    type_control_metrics: Dict[str, dict] = {}
    detail_sum_metrics: Dict[str, dict] = {}
    detail_control_metrics: Dict[str, dict] = {}
    detail_presence_by_metric: Dict[str, Tuple[bool, bool]] = {}

    for idx, metric in enumerate(SECTION_3_METRICS):
        key = f"m{idx}"
        dim_key = section3_metric_dim_key(metric)
        raw_total = f"{metric['indicator']}_1"
        raw_detail = f"{metric['indicator']}_2"

        base_total_exists = (raw_total, dim_key) in base_total_map
        report_total_exists = (raw_total, dim_key) in report_total_map
        total_triplet = observed_triplet(
            base_total_map.get((raw_total, dim_key), 0.0),
            report_total_map.get((raw_total, dim_key), 0.0),
            base_total_exists,
            report_total_exists,
            "х",
        )
        total_metrics[key] = total_triplet

        type_base_sum = 0.0
        type_report_sum = 0.0
        any_base_type_exists = False
        any_report_type_exists = False
        for type_code in OFFICIAL_MO_TYPE_CODES:
            base_type_exists = (raw_total, type_code, dim_key) in base_type_map
            report_type_exists = (raw_total, type_code, dim_key) in report_type_map
            type_triplet = observed_triplet(
                base_type_map.get((raw_total, type_code, dim_key), 0.0),
                report_type_map.get((raw_total, type_code, dim_key), 0.0),
                base_type_exists,
                report_type_exists,
                "х",
            )
            type_metrics_by_code[type_code][key] = type_triplet
            if isinstance(type_triplet["base"], (int, float)):
                type_base_sum += float(type_triplet["base"])
            if isinstance(type_triplet["report"], (int, float)):
                type_report_sum += float(type_triplet["report"])
            any_base_type_exists = any_base_type_exists or base_type_exists
            any_report_type_exists = any_report_type_exists or report_type_exists

        type_sum_triplet = observed_triplet(
            type_base_sum,
            type_report_sum,
            any_base_type_exists,
            any_report_type_exists,
            "х",
        )
        type_sum_metrics[key] = type_sum_triplet
        type_control_metrics[key] = control_triplet(total_triplet, type_sum_triplet, marker="х")

        base_detail_exists_any = any(detail_key[1] == raw_detail and detail_key[2] == dim_key for detail_key in base_detail_map)
        report_detail_exists_any = any(detail_key[1] == raw_detail and detail_key[2] == dim_key for detail_key in report_detail_map)
        detail_presence_by_metric[key] = (base_detail_exists_any, report_detail_exists_any)
        if base_detail_exists_any or report_detail_exists_any:
            detail_base_sum = sum(base_detail_map.get((item.oktmo, raw_detail, dim_key), 0.0) for item in reference_items)
            detail_report_sum = sum(report_detail_map.get((item.oktmo, raw_detail, dim_key), 0.0) for item in reference_items)
            detail_sum_triplet = observed_triplet(
                detail_base_sum,
                detail_report_sum,
                base_detail_exists_any,
                report_detail_exists_any,
                "х",
            )
            detail_sum_metrics[key] = detail_sum_triplet
            detail_control_metrics[key] = control_triplet(total_triplet, detail_sum_triplet, marker="х")
        else:
            detail_sum_metrics[key] = placeholder_triplet()
            detail_control_metrics[key] = placeholder_triplet()

    rows: List[dict] = [
        {
            "name": "Всего по муниципальному образованию",
            "row_label": 1,
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": total_metrics,
            "row_kind": "total",
        }
    ]

    for type_code in OFFICIAL_MO_TYPE_CODES:
        row = {
            "name": mo_type_row_title(type_code),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": type_metrics_by_code[type_code],
            "row_kind": "summary",
        }
        if type_code != expected_type:
            mark_inactive_type_row(row)
        rows.append(row)

    rows.extend(
        [
            {
                "name": mo_type_sum_row_title(OFFICIAL_MO_TYPE_CODES),
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_sum_metrics,
                "row_kind": "summary_total",
            },
            {
                "name": "Контроль 1. Всего по МО − сумма строк по типам 15 и 20",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_control_metrics,
                "row_kind": "control",
            },
            {
                "name": "В том числе по населённым пунктам из oktmo3.xlsx",
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_sum_metrics,
                "row_kind": "detail_total",
            },
            {
                "name": "Контроль 2. Всего по МО − сумма строк по НП из oktmo3.xlsx",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_control_metrics,
                "row_kind": "control",
            },
        ]
    )

    if unmatched_oktmos:
        rows.append(build_unmatched_oktmo_note_row(SECTION_3_METRICS, mo_oktmo, len(unmatched_oktmos)))

    for row_no, item in enumerate(reference_items, start=2):
        settlement_metrics: Dict[str, dict] = {}
        for idx, metric in enumerate(SECTION_3_METRICS):
            key = f"m{idx}"
            dim_key = section3_metric_dim_key(metric)
            raw_detail = f"{metric['indicator']}_2"
            detail_key = (item.oktmo, raw_detail, dim_key)
            base_detail_exists_any, report_detail_exists_any = detail_presence_by_metric[key]
            if base_detail_exists_any or report_detail_exists_any:
                if detail_key in matched_keys:
                    settlement_metrics[key] = observed_triplet(
                        base_detail_map.get(detail_key, 0.0),
                        report_detail_map.get(detail_key, 0.0),
                        detail_key in base_detail_map,
                        detail_key in report_detail_map,
                        "х",
                    )
                else:
                    settlement_metrics[key] = placeholder_triplet()
            else:
                settlement_metrics[key] = placeholder_triplet()

        rows.append(
            {
                "name": item.name,
                "row_label": row_no,
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": item.oktmo,
                "metrics": settlement_metrics,
                "row_kind": "detail",
            }
        )

    return rows


def section4_metric_dim_key(metric: dict) -> str:
    """Ключ измерения для метрики Раздела 4."""
    if metric.get("dim_field") in {"mostep", "water_type", "kanal"}:
        return clean_code(metric.get("dim_value"))
    return ""


def prepare_section4_dim_keys(df: pd.DataFrame) -> pd.DataFrame:
    """Добавление унифицированного ключа разреза для raw-строк Раздела 4."""
    out = df.copy()
    out["dim_key"] = ""
    mostep_mask = out["indicator"].isin(SECTION_4_MOSTEP_INDICATOR_CODES)
    water_mask = out["indicator"].isin(SECTION_4_WATER_INDICATOR_CODES)
    kanal_mask = out["indicator"].isin(SECTION_4_KANAL_INDICATOR_CODES)
    out.loc[mostep_mask, "dim_key"] = out.loc[mostep_mask, "mostep"]
    out.loc[water_mask, "dim_key"] = out.loc[water_mask, "water_type"]
    out.loc[kanal_mask, "dim_key"] = out.loc[kanal_mask, "kanal"]
    out["dim_key"] = out["dim_key"].map(clean_code)
    return out


def validate_section4_raw_topology(df: pd.DataFrame, label: str) -> List[str]:
    """Строгая валидация raw-структуры Раздела 4: _1 только МО, _2 только НП."""
    warnings: List[str] = []
    subset = df[df["indicator"].isin(SECTION_4_INDICATOR_SET)].copy()
    if subset.empty:
        return warnings

    expected_raw_codes = SECTION_4_RAW_TOTAL_CODES | SECTION_4_RAW_DETAIL_CODES
    unexpected_raw_codes = sorted({code for code in subset["indicator_raw"] if code not in expected_raw_codes})
    if unexpected_raw_codes:
        raise ValueError(
            f"{label}: в Разделе 4 обнаружены неожиданные raw-коды показателей. "
            f"Ожидались только _1/_2 для {', '.join(SECTION_4_INDICATOR_CODES)}; найдено: {', '.join(unexpected_raw_codes)}"
        )

    bad_total = subset[
        subset["indicator_raw"].isin(SECTION_4_RAW_TOTAL_CODES)
        & ~subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_total.empty:
        sample = bad_total[["indicator_raw", "oktmo", "mostep", "water_type", "kanal", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 raw _1 обнаружен не на уровне МО. Примеры: {sample}")

    bad_detail = subset[
        subset["indicator_raw"].isin(SECTION_4_RAW_DETAIL_CODES)
        & subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_detail.empty:
        sample = bad_detail[["indicator_raw", "oktmo", "mostep", "water_type", "kanal", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 raw _2 обнаружен не на уровне населённого пункта. Примеры: {sample}")

    bad_total_missing_type = subset[
        subset["indicator_raw"].isin(SECTION_4_RAW_TOTAL_CODES)
        & (subset["mo_type"] == "")
    ].copy()
    if not bad_total_missing_type.empty:
        sample = bad_total_missing_type[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 4 raw _1 содержит пустой тип МО. "
            f"Для raw _1 обязателен официальный код типа МО {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    bad_total_type = subset[
        subset["indicator_raw"].isin(SECTION_4_RAW_TOTAL_CODES)
        & ~subset["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
    ].copy()
    if not bad_total_type.empty:
        sample = bad_total_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 4 raw _1 содержит недопустимый тип МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    detail_with_mo_type = subset[
        subset["indicator_raw"].isin(SECTION_4_RAW_DETAIL_CODES)
        & (subset["mo_type"] != "")
    ].copy()
    if not detail_with_mo_type.empty:
        invalid_detail_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_detail_mo_type.empty:
            sample = invalid_detail_mo_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 4 raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        prepared = prepare_section4_dim_keys(detail_with_mo_type)
        detail_type_conflicts = (
            prepared.groupby(["indicator_raw", "oktmo", "dim_key"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 4 для одних и тех же raw _2-строк обнаружены разные коды типа МО. Примеры: {sample}"
            )

        # Для Раздела 4 заполненный mo_type в raw _2 не влияет на
        # построение детализации по населённым пунктам, поэтому отдельное
        # предупреждение пользователю не показываем.

    for dim_field in SECTION_4_FORBIDDEN_DIM_FIELDS:
        bad_dim = subset[subset[dim_field] != ""].copy()
        if not bad_dim.empty:
            sample = bad_dim[["indicator_raw", "oktmo", dim_field, "okpo"]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 4 обнаружено заполнение постороннего разреза {dim_field}. Примеры: {sample}"
            )

    mostep_subset = subset[subset["indicator"].isin(SECTION_4_MOSTEP_INDICATOR_CODES)].copy()
    missing_mostep = mostep_subset[mostep_subset["mostep"] == ""].copy()
    if not missing_mostep.empty:
        sample = missing_mostep[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 обнаружены строки без обязательного разреза mostep. Примеры: {sample}")
    bad_mostep = mostep_subset[~mostep_subset["mostep"].isin(SECTION_4_ALLOWED_MOSTEP_VALUES)].copy()
    if not bad_mostep.empty:
        sample = bad_mostep[["indicator_raw", "oktmo", "mostep", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 обнаружены строки с mostep вне официального шаблона. Примеры: {sample}")
    if not mostep_subset[mostep_subset["water_type"] != ""].empty or not mostep_subset[mostep_subset["kanal"] != ""].empty:
        sample = mostep_subset[(mostep_subset["water_type"] != "") | (mostep_subset["kanal"] != "")][
            ["indicator_raw", "oktmo", "mostep", "water_type", "kanal", "okpo"]
        ].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 показатели с разрезом mostep содержат посторонние разрезы. Примеры: {sample}")

    water_subset = subset[subset["indicator"].isin(SECTION_4_WATER_INDICATOR_CODES)].copy()
    missing_water = water_subset[water_subset["water_type"] == ""].copy()
    if not missing_water.empty:
        sample = missing_water[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 обнаружены строки без обязательного разреза water_type. Примеры: {sample}")
    bad_water = water_subset[~water_subset["water_type"].isin(SECTION_4_ALLOWED_WATER_VALUES)].copy()
    if not bad_water.empty:
        sample = bad_water[["indicator_raw", "oktmo", "water_type", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 обнаружены строки с water_type вне официального шаблона. Примеры: {sample}")
    if not water_subset[water_subset["mostep"] != ""].empty or not water_subset[water_subset["kanal"] != ""].empty:
        sample = water_subset[(water_subset["mostep"] != "") | (water_subset["kanal"] != "")][
            ["indicator_raw", "oktmo", "mostep", "water_type", "kanal", "okpo"]
        ].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 показатели с разрезом water_type содержат посторонние разрезы. Примеры: {sample}")

    kanal_subset = subset[subset["indicator"].isin(SECTION_4_KANAL_INDICATOR_CODES)].copy()
    missing_kanal = kanal_subset[kanal_subset["kanal"] == ""].copy()
    if not missing_kanal.empty:
        sample = missing_kanal[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 обнаружены строки без обязательного разреза kanal. Примеры: {sample}")
    bad_kanal = kanal_subset[~kanal_subset["kanal"].isin(SECTION_4_ALLOWED_KANAL_VALUES)].copy()
    if not bad_kanal.empty:
        sample = bad_kanal[["indicator_raw", "oktmo", "kanal", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 обнаружены строки с kanal вне официального шаблона. Примеры: {sample}")
    if not kanal_subset[kanal_subset["mostep"] != ""].empty or not kanal_subset[kanal_subset["water_type"] != ""].empty:
        sample = kanal_subset[(kanal_subset["mostep"] != "") | (kanal_subset["water_type"] != "")][
            ["indicator_raw", "oktmo", "mostep", "water_type", "kanal", "okpo"]
        ].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 показатели с разрезом kanal содержат посторонние разрезы. Примеры: {sample}")

    no_dim_subset = subset[
        ~subset["indicator"].isin(SECTION_4_MOSTEP_INDICATOR_CODES | SECTION_4_WATER_INDICATOR_CODES | SECTION_4_KANAL_INDICATOR_CODES)
    ].copy()
    bad_no_dim = no_dim_subset[
        (no_dim_subset["mostep"] != "") | (no_dim_subset["water_type"] != "") | (no_dim_subset["kanal"] != "")
    ].copy()
    if not bad_no_dim.empty:
        sample = bad_no_dim[["indicator_raw", "oktmo", "mostep", "water_type", "kanal", "okpo"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в Разделе 4 показатели без официальных разрезов содержат посторонние dim-поля. Примеры: {sample}")

    return warnings


def validate_section4_mo_source(df: pd.DataFrame, label: str, mo: dict) -> None:
    """Проверка raw _1-строк Раздела 4 для выбранного МО."""
    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])

    subset = df[
        df["indicator_raw"].isin(SECTION_4_RAW_TOTAL_CODES)
        & (df["oktmo"] == mo_oktmo)
    ].copy()
    if subset.empty:
        raise ValueError(
            f"{label}: в ПБД отсутствуют raw _1-строки Раздела 4 для МО {mo['name']} ({mo_oktmo})."
        )

    bad_okpo_rows = subset[subset["okpo"] != mo_okpo].copy()
    if not bad_okpo_rows.empty:
        sample = bad_okpo_rows[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: Раздел 4 для МО {mo['name']} содержит raw _1-строки с ОКПО, не совпадающим с МО.xlsx. "
            f"Ожидался {mo_okpo}. Примеры: {sample}"
        )

    bad_type_rows = subset[subset["mo_type"] != expected_type].copy()
    if not bad_type_rows.empty:
        sample = bad_type_rows[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: Раздел 4 для МО {mo['name']} содержит raw _1-строки с типом МО, не совпадающим с МО.xlsx. "
            f"Ожидался тип {expected_type}. Примеры: {sample}"
        )


def build_section4_total_maps(df: pd.DataFrame, mo_oktmo: str) -> Tuple[Dict[Tuple[str, str], float], Dict[Tuple[str, str, str], float]]:
    """Карты raw _1 для Раздела 4: итоги по МО и строки по типам 15/20."""
    subset = df[
        df["indicator_raw"].isin(SECTION_4_RAW_TOTAL_CODES)
        & (df["oktmo"] == clean_code(mo_oktmo, 11))
    ].copy()
    total_map: Dict[Tuple[str, str], float] = {}
    type_map: Dict[Tuple[str, str, str], float] = {}
    if subset.empty:
        return total_map, type_map

    subset = prepare_section4_dim_keys(subset)
    grouped_total = grouped_sum_preserve_missing(subset, ["indicator_raw", "dim_key"])
    for _, row in grouped_total.iterrows():
        total_map[(normalize_text(row["indicator_raw"]), clean_code(row["dim_key"]))] = float(row["value"])

    grouped_type = grouped_sum_preserve_missing(subset, ["indicator_raw", "mo_type", "dim_key"])
    for _, row in grouped_type.iterrows():
        type_map[
            (
                normalize_text(row["indicator_raw"]),
                clean_code(row["mo_type"]),
                clean_code(row["dim_key"]),
            )
        ] = float(row["value"])

    return total_map, type_map


def build_section4_detail_map(df: pd.DataFrame, mo_okpo: str) -> Dict[Tuple[str, str, str], float]:
    """Карта raw _2 Раздела 4 по точному ОКПО выбранного МО."""
    subset = df[
        df["indicator_raw"].isin(SECTION_4_RAW_DETAIL_CODES)
        & (df["okpo"] == clean_code(mo_okpo, OKPO_WIDTH))
    ].copy()
    detail_map: Dict[Tuple[str, str, str], float] = {}
    if subset.empty:
        return detail_map

    subset = prepare_section4_dim_keys(subset)
    grouped = grouped_sum_preserve_missing(subset, ["oktmo", "indicator_raw", "dim_key"])
    for _, row in grouped.iterrows():
        detail_map[
            (
                clean_code(row["oktmo"], 11),
                normalize_text(row["indicator_raw"]),
                clean_code(row["dim_key"]),
            )
        ] = float(row["value"])
    return detail_map


def build_section4_rows(
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    sopr_agg: Optional[SoprAggregator] = None,
) -> List[dict]:
    """Строгое построение Раздела 4: raw _1 для итогов/типов, raw _2 для детализации."""
    validate_section4_mo_source(base_agg.df, "Базовый год", mo)
    validate_section4_mo_source(report_agg.df, "Отчётный год", mo)

    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])
    reference_items = build_settlement_items(oktmo3_df, mo_oktmo)
    reference_oktmos = {item.oktmo for item in reference_items}

    base_total_map, base_type_map = build_section4_total_maps(base_agg.df, mo_oktmo)
    report_total_map, report_type_map = build_section4_total_maps(report_agg.df, mo_oktmo)
    base_detail_map = build_section4_detail_map(base_agg.df, mo_okpo)
    report_detail_map = build_section4_detail_map(report_agg.df, mo_okpo)

    detail_keys = set(base_detail_map) | set(report_detail_map)
    unmatched_oktmos = sorted({key[0] for key in detail_keys if key[0] not in reference_oktmos})

    total_metrics: Dict[str, dict] = {}
    type_metrics_by_code: Dict[str, Dict[str, dict]] = {type_code: {} for type_code in OFFICIAL_MO_TYPE_CODES}
    type_sum_metrics: Dict[str, dict] = {}
    type_control_metrics: Dict[str, dict] = {}
    detail_sum_metrics: Dict[str, dict] = {}
    detail_control_metrics: Dict[str, dict] = {}
    detail_presence_by_metric: Dict[str, Tuple[bool, bool]] = {}

    for idx, metric in enumerate(SECTION_4_METRICS):
        key = f"m{idx}"
        dim_key = section4_metric_dim_key(metric)
        raw_total = f"{metric['indicator']}_1"
        raw_detail = f"{metric['indicator']}_2"

        base_total_exists = (raw_total, dim_key) in base_total_map
        report_total_exists = (raw_total, dim_key) in report_total_map
        total_triplet = observed_triplet(
            base_total_map.get((raw_total, dim_key), 0.0),
            report_total_map.get((raw_total, dim_key), 0.0),
            base_total_exists,
            report_total_exists,
            "х",
        )
        total_metrics[key] = total_triplet

        for type_code in OFFICIAL_MO_TYPE_CODES:
            base_type_exists = (raw_total, type_code, dim_key) in base_type_map
            report_type_exists = (raw_total, type_code, dim_key) in report_type_map
            type_triplet = observed_triplet(
                base_type_map.get((raw_total, type_code, dim_key), 0.0),
                report_type_map.get((raw_total, type_code, dim_key), 0.0),
                base_type_exists,
                report_type_exists,
                "х",
            )
            type_metrics_by_code[type_code][key] = type_triplet

        base_type_exists_any = any((raw_total, type_code, dim_key) in base_type_map for type_code in OFFICIAL_MO_TYPE_CODES)
        report_type_exists_any = any((raw_total, type_code, dim_key) in report_type_map for type_code in OFFICIAL_MO_TYPE_CODES)
        type_sum_metrics[key] = observed_triplet(
            float(type_metrics_by_code["15"][key].get("base", 0) if isinstance(type_metrics_by_code["15"][key].get("base"), (int, float)) else 0)
            + float(type_metrics_by_code["20"][key].get("base", 0) if isinstance(type_metrics_by_code["20"][key].get("base"), (int, float)) else 0),
            float(type_metrics_by_code["15"][key].get("report", 0) if isinstance(type_metrics_by_code["15"][key].get("report"), (int, float)) else 0)
            + float(type_metrics_by_code["20"][key].get("report", 0) if isinstance(type_metrics_by_code["20"][key].get("report"), (int, float)) else 0),
            base_type_exists_any,
            report_type_exists_any,
            "х",
        )
        type_control_metrics[key] = control_triplet(total_triplet, type_sum_metrics[key], marker="х")

        base_detail_exists_any = any(detail_key[1] == raw_detail and detail_key[2] == dim_key for detail_key in base_detail_map)
        report_detail_exists_any = any(detail_key[1] == raw_detail and detail_key[2] == dim_key for detail_key in report_detail_map)
        detail_presence_by_metric[key] = (base_detail_exists_any, report_detail_exists_any)

        if not base_detail_exists_any and not report_detail_exists_any:
            detail_sum_metrics[key] = placeholder_triplet()
            detail_control_metrics[key] = placeholder_triplet()
            continue

        base_detail_sum = sum(base_detail_map.get((item.oktmo, raw_detail, dim_key), 0.0) for item in reference_items)
        report_detail_sum = sum(report_detail_map.get((item.oktmo, raw_detail, dim_key), 0.0) for item in reference_items)
        base_detail_full = base_detail_exists_any and base_total_exists and abs(base_total_map.get((raw_total, dim_key), 0.0) - base_detail_sum) < 1e-9
        report_detail_full = report_detail_exists_any and report_total_exists and abs(report_total_map.get((raw_total, dim_key), 0.0) - report_detail_sum) < 1e-9

        detail_triplet = observed_triplet(
            base_detail_sum,
            report_detail_sum,
            base_detail_full,
            report_detail_full,
            "х",
        )
        detail_sum_metrics[key] = detail_triplet
        detail_control_metrics[key] = control_triplet(total_triplet, detail_triplet, marker="х")

    rows: List[dict] = [
        {
            "name": "Всего по муниципальному образованию",
            "row_label": 1,
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": total_metrics,
            "row_kind": "total",
        }
    ]

    for type_code in OFFICIAL_MO_TYPE_CODES:
        row = {
            "name": mo_type_row_title(type_code),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": type_metrics_by_code[type_code],
            "row_kind": "summary",
        }
        if type_code != expected_type:
            mark_inactive_type_row(row)
        rows.append(row)

    rows.extend(
        [
            {
                "name": mo_type_sum_row_title(OFFICIAL_MO_TYPE_CODES),
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_sum_metrics,
                "row_kind": "summary_total",
            },
            {
                "name": "Контроль 1. Всего по МО − сумма строк по типам 15 и 20",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_control_metrics,
                "row_kind": "control",
            },
            {
                "name": "В том числе по населенным пунктам",
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_sum_metrics,
                "row_kind": "detail_total",
            },
            {
                "name": "Контроль расхождения: всего МО минус исходная сумма по населённым пунктам",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_control_metrics,
                "row_kind": "control",
            },
        ]
    )

    if unmatched_oktmos:
        rows.append(build_unmatched_oktmo_note_row(SECTION_4_METRICS, mo_oktmo, len(unmatched_oktmos)))

    for item in reference_items:
        settlement_metrics: Dict[str, dict] = {}
        for idx, metric in enumerate(SECTION_4_METRICS):
            key = f"m{idx}"
            dim_key = section4_metric_dim_key(metric)
            raw_detail = f"{metric['indicator']}_2"
            base_detail_exists_any, report_detail_exists_any = detail_presence_by_metric[key]
            base_exists = (item.oktmo, raw_detail, dim_key) in base_detail_map
            report_exists = (item.oktmo, raw_detail, dim_key) in report_detail_map
            triplet = observed_triplet(
                base_detail_map.get((item.oktmo, raw_detail, dim_key), 0.0),
                report_detail_map.get((item.oktmo, raw_detail, dim_key), 0.0),
                base_exists,
                report_exists,
                "х",
            )
            settlement_metrics[key] = triplet

        rows.append(
            {
                "name": item.name,
                "row_label": item.seq,
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": item.oktmo,
                "metrics": settlement_metrics,
                "row_kind": "detail",
            }
        )

    return append_section4_dynamic_issue_notes(rows)


def validate_simple_raw_topology(
    df: pd.DataFrame,
    label: str,
    *,
    section_title: str,
    indicator_set: Set[str],
    indicator_codes: List[str],
    raw_total_codes: Set[str],
    raw_detail_codes: Set[str],
    forbidden_dim_fields: List[str],
) -> List[str]:
    """Строгая валидация raw-структуры для простых разделов без dim-разрезов."""
    warnings: List[str] = []
    subset = df[df["indicator"].isin(indicator_set)].copy()
    if subset.empty:
        return warnings

    expected_raw_codes = raw_total_codes | raw_detail_codes
    unexpected_raw_codes = sorted({code for code in subset["indicator_raw"] if code not in expected_raw_codes})
    if unexpected_raw_codes:
        raise ValueError(
            f"{label}: в {section_title} обнаружены неожиданные raw-коды показателей. "
            f"Ожидались только _1/_2 для {', '.join(indicator_codes)}; найдено: {', '.join(unexpected_raw_codes)}"
        )

    bad_total = subset[
        subset["indicator_raw"].isin(raw_total_codes)
        & ~subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_total.empty:
        sample = bad_total[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в {section_title} raw _1 обнаружен не на уровне МО. Примеры: {sample}")

    bad_detail = subset[
        subset["indicator_raw"].isin(raw_detail_codes)
        & subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_detail.empty:
        sample = bad_detail[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(f"{label}: в {section_title} raw _2 обнаружен не на уровне населённого пункта. Примеры: {sample}")

    bad_total_missing_type = subset[
        subset["indicator_raw"].isin(raw_total_codes)
        & (subset["mo_type"] == "")
    ].copy()
    if not bad_total_missing_type.empty:
        sample = bad_total_missing_type[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в {section_title} raw _1 содержит пустой тип МО. "
            f"Для каждой raw _1-строки поле mo_type обязательно и должно содержать официальный код 15 или 20. Примеры: {sample}"
        )

    bad_total_type = subset[
        subset["indicator_raw"].isin(raw_total_codes)
        & ~subset["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
    ].copy()
    if not bad_total_type.empty:
        sample = bad_total_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в {section_title} raw _1 содержит недопустимый тип МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    detail_with_mo_type = subset[
        subset["indicator_raw"].isin(raw_detail_codes)
        & (subset["mo_type"] != "")
    ].copy()
    if not detail_with_mo_type.empty:
        invalid_detail_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_detail_mo_type.empty:
            sample = invalid_detail_mo_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в {section_title} raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        detail_type_conflicts = (
            detail_with_mo_type.groupby(["indicator_raw", "oktmo"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                f"{label}: в {section_title} для одних и тех же raw _2-строк обнаружены разные коды типа МО. "
                f"Примеры: {sample}"
            )

        # Для простых разделов заполненный mo_type в raw _2 не влияет на
        # детализацию по населённым пунктам, поэтому отдельное предупреждение
        # пользователю не показываем.

    for dim_field in forbidden_dim_fields:
        bad_dim = subset[subset[dim_field] != ""].copy()
        if not bad_dim.empty:
            sample = bad_dim[["indicator_raw", "oktmo", "okpo", dim_field]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в {section_title} обнаружено заполнение постороннего разреза {dim_field}. "
                f"Для этого раздела дополнительные dim-разрезы не допускаются. Примеры: {sample}"
            )

    return warnings


def validate_simple_mo_source(
    df: pd.DataFrame,
    label: str,
    mo: dict,
    *,
    section_title: str,
    raw_total_codes: Set[str],
) -> None:
    """Проверка raw _1-строк простого раздела для выбранного МО."""
    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])

    subset = df[
        df["indicator_raw"].isin(raw_total_codes)
        & (df["oktmo"] == mo_oktmo)
    ].copy()
    if subset.empty:
        raise ValueError(
            f"{label}: в ПБД отсутствуют обязательные raw _1-строки {section_title} для МО {mo['name']} ({mo_oktmo}). "
            "Невозможно честно построить итоги раздела и строки по типам 15/20."
        )

    bad_okpo_rows = subset[subset["okpo"] != mo_okpo].copy()
    if not bad_okpo_rows.empty:
        sample = bad_okpo_rows[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: {section_title} для МО {mo['name']} содержит raw _1-строки с ОКПО, не совпадающим с МО.xlsx. "
            f"Ожидался {mo_okpo}. Примеры: {sample}"
        )

    bad_type_rows = subset[subset["mo_type"] != expected_type].copy()
    if not bad_type_rows.empty:
        sample = bad_type_rows[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: {section_title} для МО {mo['name']} содержит raw _1-строки с типом МО, не совпадающим с МО.xlsx. "
            f"Ожидался тип {expected_type}. Примеры: {sample}"
        )


def build_simple_total_maps(
    df: pd.DataFrame,
    mo_oktmo: str,
    *,
    raw_total_codes: Set[str],
) -> Tuple[Dict[str, float], Dict[Tuple[str, str], float]]:
    """Карты raw _1 для простого раздела: итоги по МО и строки по типам 15/20."""
    subset = df[
        df["indicator_raw"].isin(raw_total_codes)
        & (df["oktmo"] == clean_code(mo_oktmo, 11))
    ].copy()
    total_map: Dict[str, float] = {}
    type_map: Dict[Tuple[str, str], float] = {}
    if subset.empty:
        return total_map, type_map

    grouped_total = grouped_sum_preserve_missing(subset, ["indicator_raw"])
    for _, row in grouped_total.iterrows():
        total_map[normalize_text(row["indicator_raw"])] = float(row["value"])

    grouped_type = grouped_sum_preserve_missing(subset, ["indicator_raw", "mo_type"])
    for _, row in grouped_type.iterrows():
        type_map[(normalize_text(row["indicator_raw"]), clean_code(row["mo_type"]))] = float(row["value"])

    return total_map, type_map


def build_simple_detail_map(
    df: pd.DataFrame,
    mo_okpo: str,
    *,
    section_title: str,
    raw_detail_codes: Set[str],
) -> Dict[Tuple[str, str], float]:
    """Карта raw _2 простого раздела по точному ОКПО выбранного МО."""
    subset = df[
        df["indicator_raw"].isin(raw_detail_codes)
        & (df["okpo"] == clean_code(mo_okpo, OKPO_WIDTH))
    ].copy()
    detail_map: Dict[Tuple[str, str], float] = {}
    if subset.empty:
        return detail_map

    detail_with_mo_type = subset[subset["mo_type"] != ""].copy()
    if not detail_with_mo_type.empty:
        invalid_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_mo_type.empty:
            sample = invalid_mo_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                f"{section_title}: raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        detail_type_conflicts = (
            detail_with_mo_type.groupby(["oktmo", "indicator_raw"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                f"{section_title}: raw _2 содержит несколько разных кодов типа МО для одной и той же строки детализации. "
                f"Примеры: {sample}"
            )

    grouped = grouped_sum_preserve_missing(subset, ["oktmo", "indicator_raw"])
    for _, row in grouped.iterrows():
        detail_map[(clean_code(row["oktmo"], 11), normalize_text(row["indicator_raw"]))] = float(row["value"])
    return detail_map


def build_simple_section_rows(
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    *,
    section_name_genitive: str,
    section_name_locative: str,
    metrics: List[dict],
    raw_total_codes: Set[str],
    raw_detail_codes: Set[str],
) -> List[dict]:
    """Строгое построение простого раздела: raw _1 для итогов/типов, raw _2 для детализации."""
    validate_simple_mo_source(
        base_agg.df,
        "Базовый год",
        mo,
        section_title=section_name_genitive,
        raw_total_codes=raw_total_codes,
    )
    validate_simple_mo_source(
        report_agg.df,
        "Отчётный год",
        mo,
        section_title=section_name_genitive,
        raw_total_codes=raw_total_codes,
    )

    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])
    reference_items = build_settlement_items(oktmo3_df, mo_oktmo)
    reference_oktmos = {item.oktmo for item in reference_items}

    base_total_map, base_type_map = build_simple_total_maps(
        base_agg.df,
        mo_oktmo,
        raw_total_codes=raw_total_codes,
    )
    report_total_map, report_type_map = build_simple_total_maps(
        report_agg.df,
        mo_oktmo,
        raw_total_codes=raw_total_codes,
    )
    base_detail_map = build_simple_detail_map(
        base_agg.df,
        mo_okpo,
        section_title=section_name_locative,
        raw_detail_codes=raw_detail_codes,
    )
    report_detail_map = build_simple_detail_map(
        report_agg.df,
        mo_okpo,
        section_title=section_name_locative,
        raw_detail_codes=raw_detail_codes,
    )

    detail_keys = set(base_detail_map) | set(report_detail_map)
    matched_keys = {key for key in detail_keys if key[0] in reference_oktmos}
    unmatched_oktmos = sorted({key[0] for key in detail_keys if key[0] not in reference_oktmos})

    total_metrics: Dict[str, dict] = {}
    type_metrics_by_code: Dict[str, Dict[str, dict]] = {type_code: {} for type_code in OFFICIAL_MO_TYPE_CODES}
    type_sum_metrics: Dict[str, dict] = {}
    type_control_metrics: Dict[str, dict] = {}
    detail_sum_metrics: Dict[str, dict] = {}
    detail_control_metrics: Dict[str, dict] = {}
    detail_presence_by_metric: Dict[str, Tuple[bool, bool]] = {}

    for idx, metric in enumerate(metrics):
        key = f"m{idx}"
        raw_total = f"{metric['indicator']}_1"
        raw_detail = f"{metric['indicator']}_2"

        base_total_exists = raw_total in base_total_map
        report_total_exists = raw_total in report_total_map
        total_triplet = observed_triplet(
            base_total_map.get(raw_total, 0.0),
            report_total_map.get(raw_total, 0.0),
            base_total_exists,
            report_total_exists,
            "х",
        )
        total_metrics[key] = total_triplet

        type_base_sum = 0.0
        type_report_sum = 0.0
        any_base_type_exists = False
        any_report_type_exists = False
        for type_code in OFFICIAL_MO_TYPE_CODES:
            base_type_exists = (raw_total, type_code) in base_type_map
            report_type_exists = (raw_total, type_code) in report_type_map
            type_triplet = observed_triplet(
                base_type_map.get((raw_total, type_code), 0.0),
                report_type_map.get((raw_total, type_code), 0.0),
                base_type_exists,
                report_type_exists,
                "х",
            )
            type_metrics_by_code[type_code][key] = type_triplet
            if isinstance(type_triplet["base"], (int, float)):
                type_base_sum += float(type_triplet["base"])
            if isinstance(type_triplet["report"], (int, float)):
                type_report_sum += float(type_triplet["report"])
            any_base_type_exists = any_base_type_exists or base_type_exists
            any_report_type_exists = any_report_type_exists or report_type_exists

        type_sum_triplet = observed_triplet(
            type_base_sum,
            type_report_sum,
            any_base_type_exists,
            any_report_type_exists,
            "х",
        )
        type_sum_metrics[key] = type_sum_triplet
        type_control_metrics[key] = control_triplet(total_triplet, type_sum_triplet, marker="х")

        base_detail_exists_any = any(detail_key[1] == raw_detail for detail_key in base_detail_map)
        report_detail_exists_any = any(detail_key[1] == raw_detail for detail_key in report_detail_map)
        detail_presence_by_metric[key] = (base_detail_exists_any, report_detail_exists_any)
        if base_detail_exists_any or report_detail_exists_any:
            detail_base_sum = sum(base_detail_map.get((item.oktmo, raw_detail), 0.0) for item in reference_items)
            detail_report_sum = sum(report_detail_map.get((item.oktmo, raw_detail), 0.0) for item in reference_items)
            detail_sum_triplet = observed_triplet(
                detail_base_sum,
                detail_report_sum,
                base_detail_exists_any,
                report_detail_exists_any,
                "х",
            )
            detail_sum_metrics[key] = detail_sum_triplet
            detail_control_metrics[key] = control_triplet(total_triplet, detail_sum_triplet, marker="х")
        else:
            detail_sum_metrics[key] = placeholder_triplet()
            detail_control_metrics[key] = placeholder_triplet()

    rows: List[dict] = [
        {
            "name": "Всего по муниципальному образованию",
            "row_label": 1,
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": total_metrics,
            "row_kind": "total",
        }
    ]

    for type_code in OFFICIAL_MO_TYPE_CODES:
        row = {
            "name": mo_type_row_title(type_code),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": type_metrics_by_code[type_code],
            "row_kind": "summary",
        }
        if type_code != expected_type:
            mark_inactive_type_row(row)
        rows.append(row)

    rows.extend(
        [
            {
                "name": mo_type_sum_row_title(OFFICIAL_MO_TYPE_CODES),
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_sum_metrics,
                "row_kind": "summary_total",
            },
            {
                "name": "Контроль 1. Всего по МО − сумма строк по типам 15 и 20",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_control_metrics,
                "row_kind": "control",
            },
            {
                "name": "В том числе по населённым пунктам из oktmo3.xlsx",
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_sum_metrics,
                "row_kind": "detail_total",
            },
            {
                "name": "Контроль 2. Всего по МО − сумма строк по НП из oktmo3.xlsx",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_control_metrics,
                "row_kind": "control",
            },
        ]
    )

    if unmatched_oktmos:
        rows.append(build_unmatched_oktmo_note_row(metrics, mo_oktmo, len(unmatched_oktmos)))

    for item in reference_items:
        settlement_metrics: Dict[str, dict] = {}
        for idx, metric in enumerate(metrics):
            key = f"m{idx}"
            raw_detail = f"{metric['indicator']}_2"
            detail_key = (item.oktmo, raw_detail)
            base_detail_exists_any, report_detail_exists_any = detail_presence_by_metric[key]
            if base_detail_exists_any or report_detail_exists_any:
                if detail_key in matched_keys:
                    settlement_metrics[key] = observed_triplet(
                        base_detail_map.get(detail_key, 0.0),
                        report_detail_map.get(detail_key, 0.0),
                        detail_key in base_detail_map,
                        detail_key in report_detail_map,
                        "х",
                    )
                else:
                    settlement_metrics[key] = placeholder_triplet()
            else:
                settlement_metrics[key] = placeholder_triplet()

        rows.append(
            {
                "name": item.name,
                "row_label": item.seq,
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": item.oktmo,
                "metrics": settlement_metrics,
                "row_kind": "detail",
            }
        )

    return rows


def validate_section5_raw_topology(df: pd.DataFrame, label: str) -> List[str]:
    """Строгая валидация raw-структуры Раздела 5: _1 только МО, _2 только НП."""
    return validate_simple_raw_topology(
        df,
        label,
        section_title="Разделе 5",
        indicator_set=SECTION_5_INDICATOR_SET,
        indicator_codes=SECTION_5_INDICATOR_CODES,
        raw_total_codes=SECTION_5_RAW_TOTAL_CODES,
        raw_detail_codes=SECTION_5_RAW_DETAIL_CODES,
        forbidden_dim_fields=SECTION_5_FORBIDDEN_DIM_FIELDS,
    )


def validate_section6_raw_topology(df: pd.DataFrame, label: str) -> List[str]:
    """Строгая валидация raw-структуры Раздела 6: _1 только МО, _2 только НП."""
    return validate_simple_raw_topology(
        df,
        label,
        section_title="Разделе 6",
        indicator_set=SECTION_6_INDICATOR_SET,
        indicator_codes=SECTION_6_INDICATOR_CODES,
        raw_total_codes=SECTION_6_RAW_TOTAL_CODES,
        raw_detail_codes=SECTION_6_RAW_DETAIL_CODES,
        forbidden_dim_fields=SECTION_6_FORBIDDEN_DIM_FIELDS,
    )


def build_section5_rows(
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
) -> List[dict]:
    """Строгое построение Раздела 5: raw _1 для итогов/типов, raw _2 для детализации."""
    return build_simple_section_rows(
        mo,
        oktmo3_df,
        base_agg,
        report_agg,
        section_name_genitive="Раздела 5",
        section_name_locative="Раздел 5",
        metrics=SECTION_5_METRICS,
        raw_total_codes=SECTION_5_RAW_TOTAL_CODES,
        raw_detail_codes=SECTION_5_RAW_DETAIL_CODES,
    )


def build_section6_rows(
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
) -> List[dict]:
    """Строгое построение Раздела 6: raw _1 для итогов/типов, raw _2 для детализации."""
    return build_simple_section_rows(
        mo,
        oktmo3_df,
        base_agg,
        report_agg,
        section_name_genitive="Раздела 6",
        section_name_locative="Раздел 6",
        metrics=SECTION_6_METRICS,
        raw_total_codes=SECTION_6_RAW_TOTAL_CODES,
        raw_detail_codes=SECTION_6_RAW_DETAIL_CODES,
    )


def write_section5_sheet(
    ws,
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    base_year: int,
    report_year: int,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """Строгая версия Раздела 5: raw _1/_2, legend, freeze E8 и сворачивание пустых НП."""
    start_section_sheet(
        ws,
        "Раздел 5. Организации здравоохранения",
        mo["name"],
        mo["okpo"],
        mo["oktmo"],
        mo["district_code"],
        freeze_panes="E8",
    )
    write_provenance_block(ws, mo, base_year, report_year, comparison_columns_by_metric)

    rows = build_section5_rows(mo, oktmo3_df, base_agg, report_agg)
    apply_comparison_columns_to_rows(mo, SECTION_5_METRICS, rows, comparison_columns_by_metric, base_year=base_year, report_year=report_year,)
    full_width = section_total_columns(SECTION_5_METRICS, comparison_columns_by_metric=comparison_columns_by_metric)
    table_start_row = 6
    data_start_row = table_start_row + 2

    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=full_width)
    ws.cell(row=5, column=1, value=SECTION_5_LEGEND_TEXT)
    style_cell(ws.cell(row=5, column=1), fill=NOTE_FILL)

    write_section_table(
        ws,
        table_start_row,
        SECTION_5_METRICS,
        rows,
        base_year,
        report_year,
        show_header_comments=False,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    apply_collapsed_empty_detail_groups(ws, rows, data_start_row)


def write_section6_sheet(
    ws,
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    base_year: int,
    report_year: int,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """Строгая версия Раздела 6: raw _1/_2, legend, freeze E8 и сворачивание пустых НП."""
    start_section_sheet(
        ws,
        "Раздел 6. Почтовая и телефонная связь",
        mo["name"],
        mo["okpo"],
        mo["oktmo"],
        mo["district_code"],
        freeze_panes="E8",
    )
    write_provenance_block(ws, mo, base_year, report_year, comparison_columns_by_metric)

    rows = build_section6_rows(mo, oktmo3_df, base_agg, report_agg)
    apply_comparison_columns_to_rows(mo, SECTION_6_METRICS, rows, comparison_columns_by_metric, base_year=base_year, report_year=report_year,)
    full_width = section_total_columns(SECTION_6_METRICS, comparison_columns_by_metric=comparison_columns_by_metric)
    table_start_row = 6
    data_start_row = table_start_row + 2

    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=full_width)
    ws.cell(row=5, column=1, value=SECTION_6_LEGEND_TEXT)
    style_cell(ws.cell(row=5, column=1), fill=NOTE_FILL)

    write_section_table(
        ws,
        table_start_row,
        SECTION_6_METRICS,
        rows,
        base_year,
        report_year,
        show_header_comments=False,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    apply_collapsed_empty_detail_groups(ws, rows, data_start_row)


def validate_section1_raw_topology(df: pd.DataFrame, label: str) -> None:
    """
    Строгая валидация raw-структуры Раздела 1:
    _1 только на уровне МО, _2 только на уровне населённого пункта,
    без посторонних разрезов.
    """
    subset = df[df["indicator"] == SECTION_1_METRICS[0]["indicator"]].copy()
    if subset.empty:
        return

    expected_raw_codes = {SECTION_1_TOTAL_RAW, SECTION_1_DETAIL_RAW}
    unexpected_raw_codes = sorted({code for code in subset["indicator_raw"] if code not in expected_raw_codes})
    if unexpected_raw_codes:
        raise ValueError(
            f"{label}: в Разделе 1 обнаружены неожиданные raw-коды показателя площади земель. "
            f"Ожидались только {SECTION_1_TOTAL_RAW} и {SECTION_1_DETAIL_RAW}; найдено: {', '.join(unexpected_raw_codes)}"
        )

    bad_total = subset[
        (subset["indicator_raw"] == SECTION_1_TOTAL_RAW)
        & ~subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_total.empty:
        sample = bad_total[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 1 raw _1 обнаружен не на уровне МО. Примеры: {sample}"
        )

    bad_detail = subset[
        (subset["indicator_raw"] == SECTION_1_DETAIL_RAW)
        & subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_detail.empty:
        sample = bad_detail[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 1 raw _2 обнаружен не на уровне населённого пункта. Примеры: {sample}"
        )

    bad_total_missing_type = subset[
        (subset["indicator_raw"] == SECTION_1_TOTAL_RAW)
        & (subset["mo_type"] == "")
    ].copy()
    if not bad_total_missing_type.empty:
        sample = bad_total_missing_type[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 1 raw _1 содержит пустой тип МО. "
            "Для строк уровня МО поле mo_type обязательно и должно содержать официальный код 15 или 20. "
            f"Примеры: {sample}"
        )

    bad_total_type = subset[
        (subset["indicator_raw"] == SECTION_1_TOTAL_RAW)
        & (subset["mo_type"] != "")
        & ~subset["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
    ].copy()
    if not bad_total_type.empty:
        sample = bad_total_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 1 raw _1 содержит недопустимый тип МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    bad_detail_type = subset[
        (subset["indicator_raw"] == SECTION_1_DETAIL_RAW)
        & (subset["mo_type"] != "")
        & ~subset["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
    ].copy()
    if not bad_detail_type.empty:
        sample = bad_detail_type[["indicator_raw", "oktmo", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 1 raw _2 содержит недопустимый тип МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    for dim_field in SECTION_1_FORBIDDEN_DIM_FIELDS:
        bad_dim = subset[subset[dim_field] != ""].copy()
        if not bad_dim.empty:
            sample = bad_dim[["indicator_raw", "oktmo", "okpo", dim_field]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 1 обнаружено заполнение постороннего разреза {dim_field}. "
                "Для показателя площади земель допустимы только ОКТМО, тип МО и служебные идентификаторы объекта. "
                f"Примеры: {sample}"
            )


def validate_section2_raw_topology(df: pd.DataFrame, label: str) -> List[str]:
    """Строгая валидация raw-структуры Раздела 2: _1 только МО, _2 только НП."""
    warnings: List[str] = []
    subset = df[df["indicator"].isin(SECTION_2_INDICATOR_SET)].copy()
    if subset.empty:
        return warnings

    expected_raw_codes = SECTION_2_RAW_TOTAL_CODES | SECTION_2_RAW_DETAIL_CODES
    unexpected_raw_codes = sorted({code for code in subset["indicator_raw"] if code not in expected_raw_codes})
    if unexpected_raw_codes:
        raise ValueError(
            f"{label}: в Разделе 2 обнаружены неожиданные raw-коды показателей. "
            f"Ожидались только _1/_2 для {', '.join(SECTION_2_INDICATOR_CODES)}; найдено: {', '.join(unexpected_raw_codes)}"
        )

    bad_total = subset[
        subset["indicator_raw"].isin(SECTION_2_RAW_TOTAL_CODES)
        & ~subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_total.empty:
        sample = bad_total[["indicator_raw", "oktmo", "okpd2", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 2 raw _1 обнаружен не на уровне МО. Примеры: {sample}"
        )

    bad_detail = subset[
        subset["indicator_raw"].isin(SECTION_2_RAW_DETAIL_CODES)
        & subset["oktmo"].str.endswith("00000")
    ].copy()
    if not bad_detail.empty:
        sample = bad_detail[["indicator_raw", "oktmo", "okpd2", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 2 raw _2 обнаружен не на уровне населённого пункта. Примеры: {sample}"
        )

    detail_with_mo_type = subset[
        subset["indicator_raw"].isin(SECTION_2_RAW_DETAIL_CODES)
        & (subset["mo_type"] != "")
    ].copy()
    if not detail_with_mo_type.empty:
        invalid_detail_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_detail_mo_type.empty:
            sample = invalid_detail_mo_type[["indicator_raw", "oktmo", "okpd2", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 2 raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        detail_type_conflicts = (
            detail_with_mo_type.groupby(["indicator_raw", "oktmo", "okpd2"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 2 для одних и тех же raw _2-строк обнаружены разные коды типа МО. "
                "Такие данные неоднозначны и не могут быть автоматически интерпретированы. "
                f"Примеры: {sample}"
            )

        # Для Раздела 2 заполненный mo_type в raw _2 допустим: разрез s_tipmunob
        # является официальным для соответствующих показателей и не влияет на
        # построение детализации по населённым пунктам, поэтому отдельное
        # предупреждение пользователю не показываем.

    bad_total_missing_type = subset[
        subset["indicator_raw"].isin(SECTION_2_RAW_TOTAL_CODES)
        & (subset["mo_type"] == "")
    ].copy()
    if not bad_total_missing_type.empty:
        sample = bad_total_missing_type[["indicator_raw", "oktmo", "okpd2", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 2 raw _1 содержит пустой тип МО. "
            "Для каждой raw _1-строки поле mo_type обязательно и должно содержать официальный код 15 или 20. "
            f"Примеры: {sample}"
        )

    bad_total_type = subset[
        subset["indicator_raw"].isin(SECTION_2_RAW_TOTAL_CODES)
        & (subset["mo_type"] != "")
        & ~subset["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
    ].copy()
    if not bad_total_type.empty:
        sample = bad_total_type[["indicator_raw", "oktmo", "okpd2", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 2 raw _1 содержит недопустимый тип МО. "
            f"Допустимы только {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
        )

    missing_okpd2 = subset[subset["okpd2"] == ""].copy()
    if not missing_okpd2.empty:
        sample = missing_okpd2[["indicator_raw", "oktmo", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 2 обнаружены строки без обязательного разреза ОКПД2. Примеры: {sample}"
        )

    for dim_field in SECTION_2_FORBIDDEN_DIM_FIELDS:
        bad_dim = subset[subset[dim_field] != ""].copy()
        if not bad_dim.empty:
            sample = bad_dim[["indicator_raw", "oktmo", "okpd2", "okpo", dim_field]].head(10).to_dict("records")
            raise ValueError(
                f"{label}: в Разделе 2 обнаружено заполнение постороннего разреза {dim_field}. "
                "Для Раздела 2 допустимы только okpd2 и, для raw _1, тип МО. "
                f"Примеры: {sample}"
            )

    allowed_mask = subset.apply(
        lambda row: row["okpd2"] in SECTION_2_ALLOWED_OKPD2.get(row["indicator"], set()),
        axis=1,
    )
    bad_okpd2 = subset[~allowed_mask].copy()
    if not bad_okpd2.empty:
        sample = bad_okpd2[["indicator_raw", "oktmo", "okpd2", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: в Разделе 2 обнаружены строки с ОКПД2 вне официального шаблона. Примеры: {sample}"
        )

    return warnings


def validate_section2_mo_source(df: pd.DataFrame, label: str, mo: dict) -> None:
    """Проверка raw _1-строк Раздела 2 для выбранного МО."""
    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])

    subset = df[
        df["indicator_raw"].isin(SECTION_2_RAW_TOTAL_CODES)
        & (df["oktmo"] == mo_oktmo)
    ].copy()
    if subset.empty:
        raise ValueError(
            f"{label}: в ПБД отсутствуют обязательные raw _1-строки Раздела 2 для МО {mo['name']} ({mo_oktmo}). "
            "Невозможно честно построить итоги раздела и строки по типам 15/20."
        )

    bad_okpo_rows = subset[subset["okpo"] != mo_okpo].copy()
    if not bad_okpo_rows.empty:
        sample = bad_okpo_rows[["indicator_raw", "oktmo", "okpd2", "okpo"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: Раздел 2 для МО {mo['name']} содержит raw _1-строки с ОКПО, не совпадающим с МО.xlsx. "
            f"Ожидался {mo_okpo}. Примеры: {sample}"
        )

    bad_type_rows = subset[subset["mo_type"] != expected_type].copy()
    if not bad_type_rows.empty:
        sample = bad_type_rows[["indicator_raw", "oktmo", "okpd2", "okpo", "mo_type"]].head(10).to_dict("records")
        raise ValueError(
            f"{label}: Раздел 2 для МО {mo['name']} содержит raw _1-строки с типом МО, не совпадающим с МО.xlsx. "
            f"Ожидался тип {expected_type}. Примеры: {sample}"
        )


def build_section2_total_maps(df: pd.DataFrame, mo_oktmo: str) -> Tuple[Dict[Tuple[str, str], float], Dict[Tuple[str, str, str], float]]:
    """Карты raw _1 для Раздела 2: итоги по МО и строки по типам 15/20."""
    subset = df[
        df["indicator_raw"].isin(SECTION_2_RAW_TOTAL_CODES)
        & (df["oktmo"] == clean_code(mo_oktmo, 11))
    ].copy()
    total_map: Dict[Tuple[str, str], float] = {}
    type_map: Dict[Tuple[str, str, str], float] = {}
    if subset.empty:
        return total_map, type_map

    grouped_total = grouped_sum_preserve_missing(subset, ["indicator_raw", "okpd2"])
    for _, row in grouped_total.iterrows():
        total_map[(normalize_text(row["indicator_raw"]), clean_code(row["okpd2"]))] = float(row["value"])

    grouped_type = grouped_sum_preserve_missing(subset, ["indicator_raw", "mo_type", "okpd2"])
    for _, row in grouped_type.iterrows():
        type_map[
            (
                normalize_text(row["indicator_raw"]),
                clean_code(row["mo_type"]),
                clean_code(row["okpd2"]),
            )
        ] = float(row["value"])

    return total_map, type_map


def build_section2_detail_map(df: pd.DataFrame, mo_okpo: str) -> Dict[Tuple[str, str, str], float]:
    """Карта raw _2 Раздела 2 по точному ОКПО выбранного МО."""
    subset = df[
        df["indicator_raw"].isin(SECTION_2_RAW_DETAIL_CODES)
        & (df["okpo"] == clean_code(mo_okpo, OKPO_WIDTH))
    ].copy()
    detail_map: Dict[Tuple[str, str, str], float] = {}
    if subset.empty:
        return detail_map

    detail_with_mo_type = subset[subset["mo_type"] != ""].copy()
    if not detail_with_mo_type.empty:
        invalid_mo_type = detail_with_mo_type[
            ~detail_with_mo_type["mo_type"].isin(OFFICIAL_MO_TYPE_CODES)
        ].copy()
        if not invalid_mo_type.empty:
            sample = invalid_mo_type[["indicator_raw", "oktmo", "okpd2", "okpo", "mo_type"]].head(10).to_dict("records")
            raise ValueError(
                "Раздел 2: raw _2 содержит недопустимый тип МО. "
                f"Допустимы только официальные коды {', '.join(OFFICIAL_MO_TYPE_CODES)}. Примеры: {sample}"
            )

        detail_type_conflicts = (
            detail_with_mo_type.groupby(["oktmo", "indicator_raw", "okpd2"], dropna=False)["mo_type"]
            .nunique()
            .reset_index(name="type_count")
        )
        bad_conflicts = detail_type_conflicts[detail_type_conflicts["type_count"] > 1].copy()
        if not bad_conflicts.empty:
            sample = bad_conflicts.head(10).to_dict("records")
            raise ValueError(
                "Раздел 2: raw _2 содержит несколько разных кодов типа МО для одной и той же строки детализации. "
                f"Примеры: {sample}"
            )

    grouped = grouped_sum_preserve_missing(subset, ["oktmo", "indicator_raw", "okpd2"])
    for _, row in grouped.iterrows():
        detail_map[
            (
                clean_code(row["oktmo"], 11),
                normalize_text(row["indicator_raw"]),
                clean_code(row["okpd2"]),
            )
        ] = float(row["value"])
    return detail_map


def build_section2_rows(
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
) -> List[dict]:
    """Строгое построение Раздела 2: raw _1 для итогов/типов, raw _2 для детализации."""
    validate_section2_mo_source(base_agg.df, "Базовый год", mo)
    validate_section2_mo_source(report_agg.df, "Отчётный год", mo)

    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    expected_type = clean_code(mo["type_settlement"])
    reference_items = build_section1_reference_settlements(oktmo3_df, mo_oktmo)
    reference_oktmos = {item.oktmo for item in reference_items}

    base_total_map, base_type_map = build_section2_total_maps(base_agg.df, mo_oktmo)
    report_total_map, report_type_map = build_section2_total_maps(report_agg.df, mo_oktmo)
    base_detail_map = build_section2_detail_map(base_agg.df, mo_okpo)
    report_detail_map = build_section2_detail_map(report_agg.df, mo_okpo)

    detail_keys = set(base_detail_map) | set(report_detail_map)
    matched_keys = {key for key in detail_keys if key[0] in reference_oktmos}
    unmatched_oktmos = sorted({key[0] for key in detail_keys if key[0] not in reference_oktmos})

    total_metrics: Dict[str, dict] = {}
    type_metrics_by_code: Dict[str, Dict[str, dict]] = {type_code: {} for type_code in OFFICIAL_MO_TYPE_CODES}
    type_sum_metrics: Dict[str, dict] = {}
    type_control_metrics: Dict[str, dict] = {}
    detail_sum_metrics: Dict[str, dict] = {}
    detail_control_metrics: Dict[str, dict] = {}
    detail_presence_by_metric: Dict[str, Tuple[bool, bool]] = {}

    for idx, metric in enumerate(SECTION_2_METRICS):
        key = f"m{idx}"
        okpd2 = clean_code(metric["dim_value"])
        raw_total = f"{metric['indicator']}_1"
        raw_detail = f"{metric['indicator']}_2"

        base_total_exists = (raw_total, okpd2) in base_total_map
        report_total_exists = (raw_total, okpd2) in report_total_map
        total_triplet = observed_triplet(
            base_total_map.get((raw_total, okpd2), 0.0),
            report_total_map.get((raw_total, okpd2), 0.0),
            base_total_exists,
            report_total_exists,
            "х",
        )
        total_metrics[key] = total_triplet

        type_base_sum = 0.0
        type_report_sum = 0.0
        any_base_type_exists = False
        any_report_type_exists = False
        for type_code in OFFICIAL_MO_TYPE_CODES:
            base_type_exists = (raw_total, type_code, okpd2) in base_type_map
            report_type_exists = (raw_total, type_code, okpd2) in report_type_map
            type_triplet = observed_triplet(
                base_type_map.get((raw_total, type_code, okpd2), 0.0),
                report_type_map.get((raw_total, type_code, okpd2), 0.0),
                base_type_exists,
                report_type_exists,
                "х",
            )
            type_metrics_by_code[type_code][key] = type_triplet
            if isinstance(type_triplet["base"], (int, float)):
                type_base_sum += float(type_triplet["base"])
            if isinstance(type_triplet["report"], (int, float)):
                type_report_sum += float(type_triplet["report"])
            any_base_type_exists = any_base_type_exists or base_type_exists
            any_report_type_exists = any_report_type_exists or report_type_exists

        type_sum_triplet = observed_triplet(
            type_base_sum,
            type_report_sum,
            any_base_type_exists,
            any_report_type_exists,
            "х",
        )
        type_sum_metrics[key] = type_sum_triplet
        type_control_metrics[key] = control_triplet(total_triplet, type_sum_triplet, marker="х")

        base_detail_exists_any = any(detail_key[1] == raw_detail and detail_key[2] == okpd2 for detail_key in base_detail_map)
        report_detail_exists_any = any(detail_key[1] == raw_detail and detail_key[2] == okpd2 for detail_key in report_detail_map)
        detail_presence_by_metric[key] = (base_detail_exists_any, report_detail_exists_any)
        if base_detail_exists_any or report_detail_exists_any:
            detail_base_sum = sum(base_detail_map.get((item.oktmo, raw_detail, okpd2), 0.0) for item in reference_items)
            detail_report_sum = sum(report_detail_map.get((item.oktmo, raw_detail, okpd2), 0.0) for item in reference_items)
            detail_sum_triplet = observed_triplet(
                detail_base_sum,
                detail_report_sum,
                base_detail_exists_any,
                report_detail_exists_any,
                "х",
            )
            detail_sum_metrics[key] = detail_sum_triplet
            detail_control_metrics[key] = control_triplet(total_triplet, detail_sum_triplet, marker="х")
        else:
            detail_sum_metrics[key] = placeholder_triplet()
            detail_control_metrics[key] = placeholder_triplet()

    rows: List[dict] = [
        {
            "name": "Всего по муниципальному образованию",
            "row_label": 1,
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": total_metrics,
            "row_kind": "total",
        }
    ]

    for type_code in OFFICIAL_MO_TYPE_CODES:
        row = {
            "name": mo_type_row_title(type_code),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": type_metrics_by_code[type_code],
            "row_kind": "summary",
        }
        if type_code != expected_type:
            mark_inactive_type_row(row)
        rows.append(row)

    rows.extend(
        [
            {
                "name": mo_type_sum_row_title(OFFICIAL_MO_TYPE_CODES),
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_sum_metrics,
                "row_kind": "summary_total",
            },
            {
                "name": "Контроль 1. Всего по МО − сумма строк по типам 15 и 20",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": type_control_metrics,
                "row_kind": "control",
            },
            {
                "name": "В том числе по населённым пунктам из oktmo3.xlsx",
                "row_label": "всего",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_sum_metrics,
                "row_kind": "detail_total",
            },
            {
                "name": "Контроль 2. Всего по МО − сумма строк по НП из oktmo3.xlsx",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": detail_control_metrics,
                "row_kind": "control",
            },
        ]
    )

    if unmatched_oktmos:
        rows.append(build_unmatched_oktmo_note_row(SECTION_2_METRICS, mo_oktmo, len(unmatched_oktmos)))

    detail_rows: List[dict] = []
    for row_no, item in enumerate(reference_items, start=2):
        settlement_metrics: Dict[str, dict] = {}
        for idx, metric in enumerate(SECTION_2_METRICS):
            key = f"m{idx}"
            okpd2 = clean_code(metric["dim_value"])
            raw_detail = f"{metric['indicator']}_2"
            detail_key = (item.oktmo, raw_detail, okpd2)
            base_detail_exists_any, report_detail_exists_any = detail_presence_by_metric[key]
            if base_detail_exists_any or report_detail_exists_any:
                if detail_key in matched_keys:
                    settlement_metrics[key] = observed_triplet(
                        base_detail_map.get(detail_key, 0.0),
                        report_detail_map.get(detail_key, 0.0),
                        detail_key in base_detail_map,
                        detail_key in report_detail_map,
                        "х",
                    )
                else:
                    settlement_metrics[key] = placeholder_triplet()
            else:
                settlement_metrics[key] = placeholder_triplet()

        detail_rows.append(
            {
                "name": item.name,
                "row_label": row_no,
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": item.oktmo,
                "metrics": settlement_metrics,
                "row_kind": "detail",
            }
        )

    rows.extend(detail_rows)
    return rows


def validate_section1_mo_source(df: pd.DataFrame, label: str, mo: dict) -> None:
    """Строгая проверка исходной строки МО по raw-коду _1."""
    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"], OKPO_WIDTH)
    district_code = clean_code(mo["district_code"])
    expected_type = clean_code(mo["type_settlement"])

    if not district_code:
        raise ValueError(
            f"{label}: для МО {mo['name']} в МО.xlsx отсутствует код района. "
            "Без официального кода района строки по типам 15/20 сформировать нельзя."
        )

    subset = df[(df["indicator_raw"] == SECTION_1_TOTAL_RAW) & (df["oktmo"] == mo_oktmo)].copy()
    if subset.empty:
        raise ValueError(
            f"{label}: в ПБД отсутствует обязательная строка {SECTION_1_TOTAL_RAW} для МО {mo['name']} ({mo_oktmo})."
        )

    okpo_values = sort_code_values(subset["okpo"])
    if okpo_values != [mo_okpo]:
        raise ValueError(
            f"{label}: для МО {mo['name']} raw-строка {SECTION_1_TOTAL_RAW} содержит ОКПО {okpo_values}, "
            f"а в МО.xlsx указан {mo_okpo}."
        )

    type_values = sort_code_values(subset["mo_type"])
    if type_values != [expected_type]:
        raise ValueError(
            f"{label}: для МО {mo['name']} raw-строка {SECTION_1_TOTAL_RAW} содержит тип {type_values}, "
            f"а в МО.xlsx указан тип {expected_type}."
        )

    district_values = sort_code_values(subset["district_code"])
    if district_values != [district_code]:
        raise ValueError(
            f"{label}: для МО {mo['name']} raw-строка {SECTION_1_TOTAL_RAW} содержит код района {district_values}, "
            f"а в МО.xlsx указан {district_code}."
        )


def aggregate_section1_detail(df: pd.DataFrame, mo_okpo: str) -> pd.DataFrame:
    """Агрегация raw-строк _2 по точному ОКПО выбранного МО."""
    subset = df[(df["indicator_raw"] == SECTION_1_DETAIL_RAW) & (df["okpo"] == clean_code(mo_okpo, OKPO_WIDTH))].copy()
    if subset.empty:
        return pd.DataFrame(columns=["oktmo", "value"])

    grouped = grouped_sum_preserve_missing(subset, "oktmo")
    grouped["oktmo"] = grouped["oktmo"].map(lambda x: clean_code(x, 11))
    return grouped[grouped["oktmo"] != ""].sort_values("oktmo").reset_index(drop=True)


def reconcile_section1_details(mo: dict, oktmo3_df: pd.DataFrame, base_agg: PBDAggregator, report_agg: PBDAggregator) -> Section1Reconciliation:
    """Строгая сверка raw _2-ОКТМО из ПБД со справочником oktmo3.xlsx."""
    mo_oktmo = clean_code(mo["oktmo"], 11)
    mo_okpo = clean_code(mo["okpo"])
    reference_items = build_section1_reference_settlements(oktmo3_df, mo_oktmo)
    reference_oktmos = {item.oktmo for item in reference_items}

    base_detail = aggregate_section1_detail(base_agg.df, mo_okpo).rename(columns={"value": "base"})
    report_detail = aggregate_section1_detail(report_agg.df, mo_okpo).rename(columns={"value": "report"})

    merged = base_detail.merge(report_detail, on="oktmo", how="outer")
    ref_lookup = oktmo3_df[["oktmo", "prefix6", "seq", "name"]].copy()
    if not merged.empty:
        merged = merged.merge(ref_lookup, on="oktmo", how="left")

    if merged.empty:
        reference_only_rows = [
            {
                "oktmo": item.oktmo,
                "name": item.name,
                "reason": "В ПБД отсутствует raw _2 в обоих годах",
                "metrics": placeholder_triplet(),
            }
            for item in reference_items
        ]
        detail_rows = [
            {
                "name": item.name,
                "row_label": row_no,
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": item.oktmo,
                "metrics": {"m0": placeholder_triplet()},
                "row_kind": "detail_reference_only",
            }
            for row_no, item in enumerate(reference_items, start=2)
        ]
        return Section1Reconciliation(
            detail_rows=detail_rows,
            unmatched_rows=[],
            reference_only_rows=reference_only_rows,
            matched_total=placeholder_triplet(),
            unmatched_total=None,
            detail_present=False,
            matched_count=0,
            unmatched_count=0,
            reference_only_count=len(reference_only_rows),
        )

    merged["base"] = pd.to_numeric(merged["base"], errors="coerce")
    merged["report"] = pd.to_numeric(merged["report"], errors="coerce")
    matched_df = merged[merged["oktmo"].isin(reference_oktmos)].copy().sort_values(["seq", "oktmo"])
    unmatched_df = merged[~merged["oktmo"].isin(reference_oktmos)].copy().sort_values("oktmo")

    def unmatched_reason(row: pd.Series) -> str:
        if pd.isna(row.get("name")):
            return "ОКТМО отсутствует в oktmo3.xlsx"
        return "ОКТМО найден в oktmo3.xlsx, но привязан к другому МО"

    unmatched_rows = []
    for _, row in unmatched_df.iterrows():
        unmatched_rows.append(
            {
                "oktmo": row["oktmo"],
                "reason": unmatched_reason(row),
                "metrics": observed_triplet(
                    0.0 if not value_is_present(row["base"]) else float(row["base"]),
                    0.0 if not value_is_present(row["report"]) else float(row["report"]),
                    value_is_present(row["base"]),
                    value_is_present(row["report"]),
                    MISSING_MARKER,
                ),
            }
        )

    base_map = {
        clean_code(row["oktmo"], 11): float(row["base"])
        for _, row in merged.iterrows()
        if value_is_present(row["base"])
    }
    report_map = {
        clean_code(row["oktmo"], 11): float(row["report"])
        for _, row in merged.iterrows()
        if value_is_present(row["report"])
    }
    present_oktmos = set(base_map) | set(report_map)

    detail_rows = []
    reference_only_rows = []
    matched_base_sum = 0.0
    matched_report_sum = 0.0
    for row_no, item in enumerate(reference_items, start=2):
        base_value = float(base_map.get(item.oktmo, 0.0))
        report_value = float(report_map.get(item.oktmo, 0.0))
        has_raw = item.oktmo in present_oktmos
        triplet = (
            observed_triplet(base_value, report_value, item.oktmo in base_map, item.oktmo in report_map, MISSING_MARKER)
            if has_raw
            else placeholder_triplet()
        )
        row_kind = "detail" if has_raw else "detail_reference_only"

        if has_raw:
            matched_base_sum += base_value
            matched_report_sum += report_value
        else:
            reference_only_rows.append(
                {
                    "oktmo": item.oktmo,
                    "name": item.name,
                    "reason": "В ПБД отсутствует raw _2 в обоих годах",
                    "metrics": triplet,
                }
            )

        detail_rows.append(
            {
                "name": item.name,
                "row_label": row_no,
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": item.oktmo,
                "metrics": {"m0": triplet},
                "row_kind": row_kind,
            }
        )

    matched_total = observed_triplet(
        matched_base_sum,
        matched_report_sum,
        bool(base_map),
        bool(report_map),
        MISSING_MARKER,
    )
    unmatched_total = None
    if unmatched_rows:
        unmatched_total = observed_triplet(
            float(unmatched_df["base"].sum(min_count=1) if not unmatched_df["base"].dropna().empty else 0.0),
            float(unmatched_df["report"].sum(min_count=1) if not unmatched_df["report"].dropna().empty else 0.0),
            not unmatched_df["base"].dropna().empty,
            not unmatched_df["report"].dropna().empty,
            MISSING_MARKER,
        )

    return Section1Reconciliation(
        detail_rows=detail_rows,
        unmatched_rows=unmatched_rows,
        reference_only_rows=reference_only_rows,
        matched_total=matched_total,
        unmatched_total=unmatched_total,
        detail_present=True,
        matched_count=len(detail_rows) - len(reference_only_rows),
        unmatched_count=len(unmatched_rows),
        reference_only_count=len(reference_only_rows),
    )


def build_section1_rows(mo: dict, oktmo3_df: pd.DataFrame, base_agg: PBDAggregator, report_agg: PBDAggregator) -> Tuple[List[dict], Section1Reconciliation]:
    """Строгое построение строк Раздела 1 только по raw-кодам _1 и _2."""
    validate_section1_mo_source(base_agg.df, "Базовый год", mo)
    validate_section1_mo_source(report_agg.df, "Отчётный год", mo)

    mo_oktmo = clean_code(mo["oktmo"], 11)
    expected_type = clean_code(mo["type_settlement"])

    base_total_exists = base_agg.raw_metric_exists(mo_oktmo, SECTION_1_TOTAL_RAW)
    report_total_exists = report_agg.raw_metric_exists(mo_oktmo, SECTION_1_TOTAL_RAW)
    total_triplet = observed_triplet(
        base_agg.raw_metric_value(mo_oktmo, SECTION_1_TOTAL_RAW),
        report_agg.raw_metric_value(mo_oktmo, SECTION_1_TOTAL_RAW),
        base_total_exists,
        report_total_exists,
        "х",
    )

    type_rows = []
    type_base_sum = 0.0
    type_report_sum = 0.0
    any_base_type_exists = False
    any_report_type_exists = False
    for type_code in OFFICIAL_MO_TYPE_CODES:
        base_type_exists = (SECTION_1_TOTAL_RAW, mo_oktmo, type_code) in base_agg.raw_oktmo_type_map
        report_type_exists = (SECTION_1_TOTAL_RAW, mo_oktmo, type_code) in report_agg.raw_oktmo_type_map
        type_triplet = observed_triplet(
            base_agg.raw_mo_type_value(mo_oktmo, type_code, SECTION_1_TOTAL_RAW),
            report_agg.raw_mo_type_value(mo_oktmo, type_code, SECTION_1_TOTAL_RAW),
            base_type_exists,
            report_type_exists,
            "х",
        )
        if isinstance(type_triplet["base"], (int, float)):
            type_base_sum += float(type_triplet["base"])
        if isinstance(type_triplet["report"], (int, float)):
            type_report_sum += float(type_triplet["report"])
        any_base_type_exists = any_base_type_exists or base_type_exists
        any_report_type_exists = any_report_type_exists or report_type_exists
        row = {
            "name": mo_type_row_title(type_code),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": {"m0": type_triplet},
            "row_kind": "summary",
        }
        if type_code != expected_type:
            mark_inactive_type_row(row)
        type_rows.append(row)

    type_sum_triplet = observed_triplet(
        type_base_sum,
        type_report_sum,
        any_base_type_exists,
        any_report_type_exists,
        "х",
    )
    control_by_type_triplet = control_triplet(total_triplet, type_sum_triplet, marker="х")

    reconciliation = reconcile_section1_details(mo, oktmo3_df, base_agg, report_agg)
    if reconciliation.detail_present:
        detail_total_triplet = reconciliation.matched_total
        control_by_detail_triplet = control_triplet(total_triplet, detail_total_triplet, marker="х")
    else:
        detail_total_triplet = reconciliation.matched_total
        control_by_detail_triplet = placeholder_triplet()

    rows = [
        {
            "name": "Всего по муниципальному образованию",
            "row_label": 1,
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": {"m0": total_triplet},
            "row_kind": "total",
        },
        *type_rows,
        {
            "name": mo_type_sum_row_title(OFFICIAL_MO_TYPE_CODES),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": {"m0": type_sum_triplet},
            "row_kind": "summary_total",
        },
        {
            "name": "Контроль 1. Всего по МО − сумма строк по типам 15 и 20",
            "row_label": "контроль",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": {"m0": control_by_type_triplet},
            "row_kind": "control",
        },
        {
            "name": "В том числе по населённым пунктам из oktmo3.xlsx",
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": {"m0": detail_total_triplet},
            "row_kind": "detail_total",
        },
        {
            "name": "Контроль 2. Всего по МО − сумма строк по НП из oktmo3.xlsx",
            "row_label": "контроль",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": {"m0": control_by_detail_triplet},
            "row_kind": "control",
        },
    ]

    if reconciliation.unmatched_rows:
        rows.append(build_unmatched_oktmo_note_row(SECTION_1_METRICS, mo_oktmo, len(reconciliation.unmatched_rows)))

    rows.extend(reconciliation.detail_rows)
    return rows, reconciliation


def build_summary_rows(
    mo_row: pd.Series,
    settlements: List[SettlementItem],
    metrics: List[dict],
    mo_type_codes: List[str],
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    include_detail_rows: bool = True,
    include_settlement_control: bool = True,
    detail_mode: str = "full",
) -> List[dict]:
    """
    Универсальное построение строк раздела:
    - итог по МО
    - строки по официальным типам муниципальных образований
    - сумма по официальным типам
    - контрольные строки
    - сумма по населенным пунктам
    - детализация по населенным пунктам
    """
    mo_oktmo = mo_row["oktmo"]
    district_code = mo_row["district_code"]
    expected_type = clean_code(mo_row.get("type_settlement", ""))

    total_metrics: Dict[str, dict] = {}
    type_metrics_by_code: Dict[str, Dict[str, dict]] = {type_code: {} for type_code in mo_type_codes}
    detail_sum_metrics: Dict[str, dict] = {}

    metric_detail_available: Dict[str, bool] = {}
    for idx, metric in enumerate(metrics):
        key = f"m{idx}"
        has_detail = False
        if detail_mode != "placeholder":
            for settlement in settlements:
                if base_agg.metric_exists(
                    settlement.oktmo,
                    metric["indicator"],
                    metric.get("dim_field"),
                    metric.get("dim_value"),
                ) or report_agg.metric_exists(
                    settlement.oktmo,
                    metric["indicator"],
                    metric.get("dim_field"),
                    metric.get("dim_value"),
                ):
                    has_detail = True
                    break
        metric_detail_available[key] = has_detail

    section_has_detail = any(metric_detail_available.values()) and detail_mode != "placeholder"

    detail_rows: List[dict] = []
    if section_has_detail:
        for settlement in settlements:
            item_metrics: Dict[str, dict] = {}
            for idx, metric in enumerate(metrics):
                key = f"m{idx}"
                if metric_detail_available[key]:
                    base_value = base_agg.metric_value(
                        settlement.oktmo,
                        metric["indicator"],
                        metric.get("dim_field"),
                        metric.get("dim_value"),
                    )
                    report_value = report_agg.metric_value(
                        settlement.oktmo,
                        metric["indicator"],
                        metric.get("dim_field"),
                        metric.get("dim_value"),
                    )
                    triplet = metric_triplet(base_value, report_value)
                else:
                    triplet = placeholder_triplet()

                item_metrics[key] = triplet

            detail_rows.append(
                {
                    "name": settlement.name,
                    "row_label": settlement.seq,
                    "mo_oktmo": mo_oktmo,
                    "settlement_oktmo": settlement.oktmo,
                    "metrics": item_metrics,
                    "row_kind": "detail",
                }
            )

    for idx, metric in enumerate(metrics):
        key = f"m{idx}"

        total_base = base_agg.metric_value(mo_oktmo, metric["indicator"], metric.get("dim_field"), metric.get("dim_value"))
        total_report = report_agg.metric_value(mo_oktmo, metric["indicator"], metric.get("dim_field"), metric.get("dim_value"))
        total_triplet = metric_triplet(total_base, total_report)
        total_metrics[key] = total_triplet

        if metric_detail_available[key]:
            detail_base_sum = sum(item["metrics"][key]["base"] for item in detail_rows)
            detail_report_sum = sum(item["metrics"][key]["report"] for item in detail_rows)
            detail_triplet = metric_triplet(detail_base_sum, detail_report_sum)
        else:
            detail_triplet = placeholder_triplet()
        detail_sum_metrics[key] = detail_triplet

    type_sum_metrics = {}
    district_control_metrics = {}
    settlement_control_metrics = {}
    for idx, metric in enumerate(metrics):
        key = f"m{idx}"

        type_base_sum = 0.0
        type_report_sum = 0.0
        for type_code in mo_type_codes:
            type_base = base_agg.district_type_value(
                district_code,
                type_code,
                metric["indicator"],
                metric.get("dim_field"),
                metric.get("dim_value"),
            )
            type_report = report_agg.district_type_value(
                district_code,
                type_code,
                metric["indicator"],
                metric.get("dim_field"),
                metric.get("dim_value"),
            )
            type_metrics_by_code[type_code][key] = metric_triplet(type_base, type_report)
            type_base_sum += type_base
            type_report_sum += type_report

        type_sum_metrics[key] = metric_triplet(
            type_base_sum,
            type_report_sum,
        )

        district_control_metrics[key] = {
            "base": round(total_metrics[key]["base"] - type_sum_metrics[key]["base"], 4),
            "report": round(total_metrics[key]["report"] - type_sum_metrics[key]["report"], 4),
            "diff": round(
                (total_metrics[key]["report"] - type_sum_metrics[key]["report"])
                - (total_metrics[key]["base"] - type_sum_metrics[key]["base"]),
                4,
            ),
        }

        if metric_detail_available[key]:
            settlement_control_metrics[key] = {
                "base": round(total_metrics[key]["base"] - detail_sum_metrics[key]["base"], 4),
                "report": round(total_metrics[key]["report"] - detail_sum_metrics[key]["report"], 4),
                "diff": round(
                    (total_metrics[key]["report"] - detail_sum_metrics[key]["report"])
                    - (total_metrics[key]["base"] - detail_sum_metrics[key]["base"]),
                    4,
                ),
            }
        else:
            settlement_control_metrics[key] = placeholder_triplet()

    rows = [
        {
            "name": "Всего по муниципальному образованию",
            "row_label": 1,
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": total_metrics,
            "row_kind": "total",
        },
        {
            "name": "Контроль расхождения: всего МО минус исходный свод по типам",
            "row_label": "контроль",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": district_control_metrics,
            "row_kind": "control",
        },
        {
            "name": "В том числе по населенным пунктам",
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": detail_sum_metrics,
            "row_kind": "detail_total",
        },
    ]

    type_rows = []
    for type_code in mo_type_codes:
        row = {
            "name": mo_type_row_title(type_code),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": type_metrics_by_code[type_code],
            "row_kind": "summary",
        }
        if type_code != expected_type and all(
            isinstance(metric_values.get("base"), (int, float))
            and isinstance(metric_values.get("report"), (int, float))
            and metric_values.get("base") == 0
            and metric_values.get("report") == 0
            for metric_values in type_metrics_by_code[type_code].values()
        ):
            mark_inactive_type_row(row)
        type_rows.append(row)

    rows[1:1] = type_rows
    rows.insert(
        1 + len(type_rows),
        {
            "name": mo_type_sum_row_title(mo_type_codes),
            "row_label": "всего",
            "mo_oktmo": mo_oktmo,
            "settlement_oktmo": "х",
            "metrics": type_sum_metrics,
            "row_kind": "summary_total",
        },
    )

    if include_settlement_control and section_has_detail:
        rows.append(
            {
                "name": "Контроль расхождения: всего МО минус исходная сумма по населённым пунктам",
                "row_label": "контроль",
                "mo_oktmo": mo_oktmo,
                "settlement_oktmo": "х",
                "metrics": settlement_control_metrics,
                "row_kind": "control",
            }
        )

    if include_detail_rows and section_has_detail:
        rows.extend(detail_rows)
    return rows


def write_section1_sheet(
    ws,
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    base_year: int,
    report_year: int,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """
    Чистая версия Раздела 1 с сохранением методологически значимых
    контрольных строк и официальной детализации по ОКТМО населённых пунктов.
    """
    start_section_sheet(
        ws,
        "Раздел 1. Территория",
        mo["name"],
        mo["okpo"],
        mo["oktmo"],
        mo["district_code"],
        freeze_panes="E8",
    )
    write_provenance_block(ws, mo, base_year, report_year, comparison_columns_by_metric)

    rows, reconciliation = build_section1_rows(mo, oktmo3_df, base_agg, report_agg)
    apply_comparison_columns_to_rows(mo, SECTION_1_METRICS, rows, comparison_columns_by_metric, base_year=base_year, report_year=report_year,)

    full_width = section_total_columns(SECTION_1_METRICS, comparison_columns_by_metric=comparison_columns_by_metric)
    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=full_width)
    ws.cell(row=5, column=1, value=SECTION_1_LEGEND_TEXT)
    style_cell(ws.cell(row=5, column=1), fill=NOTE_FILL)
    write_section_table(
        ws,
        6,
        SECTION_1_METRICS,
        rows,
        base_year,
        report_year,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )


def write_section2_sheet(
    ws,
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    base_year: int,
    report_year: int,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """Чистая строгая версия Раздела 2 без статусных и диагностических блоков."""
    start_section_sheet(
        ws,
        "Раздел 2. Объекты бытового обслуживания",
        mo["name"],
        mo["okpo"],
        mo["oktmo"],
        mo["district_code"],
        freeze_panes="E8",
    )
    write_provenance_block(ws, mo, base_year, report_year, comparison_columns_by_metric)

    rows = build_section2_rows(mo, oktmo3_df, base_agg, report_agg)
    apply_comparison_columns_to_rows(mo, SECTION_2_METRICS, rows, comparison_columns_by_metric, base_year=base_year, report_year=report_year,)
    full_width = section_total_columns(
        SECTION_2_METRICS,
        group_break_after=SECTION_2_GROUP_BREAK_AFTER,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    table_start_row = 6
    data_start_row = table_start_row + 2

    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=full_width)
    ws.cell(row=5, column=1, value=SECTION_2_LEGEND_TEXT)
    style_cell(ws.cell(row=5, column=1), fill=NOTE_FILL)

    write_section_table(
        ws,
        table_start_row,
        SECTION_2_METRICS,
        rows,
        base_year,
        report_year,
        show_header_comments=False,
        group_break_after=SECTION_2_GROUP_BREAK_AFTER,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    apply_collapsed_empty_detail_groups(ws, rows, data_start_row)


def write_section3_sheet(
    ws,
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    base_year: int,
    report_year: int,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """Чистая строгая версия Раздела 3 с raw _1/_2 и визуальным разделением блоков."""
    start_section_sheet(
        ws,
        "Раздел 3. Спортивные сооружения",
        mo["name"],
        mo["okpo"],
        mo["oktmo"],
        mo["district_code"],
        freeze_panes="E8",
    )
    write_provenance_block(ws, mo, base_year, report_year, comparison_columns_by_metric)

    rows = build_section3_rows(mo, oktmo3_df, base_agg, report_agg)
    apply_comparison_columns_to_rows(mo, SECTION_3_METRICS, rows, comparison_columns_by_metric, base_year=base_year, report_year=report_year,)
    full_width = section_total_columns(
        SECTION_3_METRICS,
        group_break_after=SECTION_3_GROUP_BREAK_AFTER,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    table_start_row = 6
    data_start_row = table_start_row + 2

    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=full_width)
    ws.cell(row=5, column=1, value=SECTION_3_LEGEND_TEXT)
    style_cell(ws.cell(row=5, column=1), fill=NOTE_FILL)

    write_section_table(
        ws,
        table_start_row,
        SECTION_3_METRICS,
        rows,
        base_year,
        report_year,
        show_header_comments=False,
        group_break_after=SECTION_3_GROUP_BREAK_AFTER,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    apply_collapsed_empty_detail_groups(ws, rows, data_start_row)


def write_section4_sheet(
    ws,
    mo: dict,
    oktmo3_df: pd.DataFrame,
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    base_year: int,
    report_year: int,
    sopr_agg: Optional[SoprAggregator] = None,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> None:
    """Строгая версия Раздела 4: raw _1/_2, legend, freeze E8 и сворачивание только полностью пустых НП."""
    start_section_sheet(
        ws,
        "Раздел 4. Коммунальная сфера",
        mo["name"],
        mo["okpo"],
        mo["oktmo"],
        mo["district_code"],
        freeze_panes="E8",
    )
    write_provenance_block(ws, mo, base_year, report_year, comparison_columns_by_metric)

    rows = build_section4_rows(mo, oktmo3_df, base_agg, report_agg, sopr_agg=sopr_agg)
    apply_comparison_columns_to_rows(mo, SECTION_4_METRICS, rows, comparison_columns_by_metric, base_year=base_year, report_year=report_year,)
    full_width = section_total_columns(
        SECTION_4_METRICS,
        group_break_after=SECTION_4_GROUP_BREAK_AFTER,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    table_start_row = 6
    data_start_row = table_start_row + 2

    ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=full_width)
    ws.cell(row=5, column=1, value=SECTION_4_LEGEND_TEXT)
    style_cell(ws.cell(row=5, column=1), fill=NOTE_FILL)

    write_section_table(
        ws,
        table_start_row,
        SECTION_4_METRICS,
        rows,
        base_year,
        report_year,
        show_header_comments=False,
        group_break_after=SECTION_4_GROUP_BREAK_AFTER,
        comparison_columns_by_metric=comparison_columns_by_metric,
    )
    apply_collapsed_empty_detail_groups(ws, rows, data_start_row)


# ============================================================
# Генерация Excel-файла с нуля
# ============================================================

def start_section_sheet(
    ws,
    title: str,
    mo_name: str,
    mo_okpo: str,
    mo_oktmo: str,
    district_code: str,
    freeze_panes: str = "E7",
) -> int:
    """Верхняя шапка листа раздела."""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.freeze_panes = freeze_panes

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
    ws["A1"] = APP_TITLE
    style_cell(ws["A1"], bold=True, fill=HEADER_FILL, center=True)

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=6)
    ws["A2"] = title
    style_cell(ws["A2"], bold=True, fill=SUBHEADER_FILL, center=True)

    ws["A3"] = "Муниципальное образование"
    ws["B3"] = mo_name
    ws["A4"] = "ОКПО"
    ws["B4"] = mo_okpo
    ws["C4"] = "ОКТМО"
    ws["D4"] = mo_oktmo
    ws["E4"] = "Код района"
    ws["F4"] = district_code

    for coord in ["A3", "B3", "A4", "B4", "C4", "D4", "E4", "F4"]:
        style_cell(ws[coord], bold=coord in {"A3", "A4", "C4", "E4"})

    return 6


def write_section_table(
    ws,
    start_row: int,
    metrics: List[dict],
    rows: List[dict],
    base_year: int,
    report_year: int,
    show_header_comments: bool = True,
    group_break_after: Optional[Union[int, Iterable[int]]] = None,
    comparison_columns_by_metric: Optional[Dict[str, List[ComparisonValueColumn]]] = None,
) -> int:
    """Отрисовка основной таблицы раздела с универсальной шапкой."""
    current_row = start_row
    group_breaks = {idx for idx in normalize_group_breaks(group_break_after) if 0 < idx < len(metrics)}
    group_fill_map = metric_group_fill_map(metrics)

    static_headers = [
        "Наименование",
        "№ строки",
        "Код ОКТМО муниципального образования",
        "Код ОКТМО населенного пункта",
    ]

    for col_idx, header in enumerate(static_headers, start=1):
        ws.merge_cells(start_row=current_row, start_column=col_idx, end_row=current_row + 1, end_column=col_idx)
        ws.cell(row=current_row, column=col_idx, value=header)
        style_cell(ws.cell(row=current_row, column=col_idx), bold=True, fill=HEADER_FILL, center=True)
        style_cell(ws.cell(row=current_row + 1, column=col_idx), bold=True, fill=HEADER_FILL, center=True)

    col = 5
    metric_widths: Dict[int, float] = {1: 42, 2: 12, 3: 20, 4: 20}
    for metric_index, metric in enumerate(metrics, start=1):
        extra_columns = (comparison_columns_by_metric or {}).get(metric_to_ref_key(metric), [])
        group_key = metric_group_key(metric)
        metric_header_fill, metric_subheader_fill = group_fill_map.get(group_key, (HEADER_FILL, SUBHEADER_FILL))

        ws.merge_cells(start_row=current_row, start_column=col, end_row=current_row, end_column=col + 2)
        header_value = metric_header_title(metric) if metric.get("header_title") else metric_display_title(metric)
        ws.cell(row=current_row, column=col, value=header_value)
        style_cell(ws.cell(row=current_row, column=col), bold=True, fill=metric_header_fill, center=True)
        if show_header_comments and metric.get("header_title"):
            ws.cell(row=current_row, column=col).comment = Comment(metric_header_comment(metric), "app.py")

        base_header_specs = [
            (0, str(base_year), BASE_YEAR_FILL),
            (1, str(report_year), REPORT_YEAR_FILL),
            (2, f"Отклонение\n({report_year}-{base_year})", DIFF_HEADER_FILL),
        ]
        for offset, subheader, fill in base_header_specs:
            ws.cell(row=current_row + 1, column=col + offset, value=subheader)
            style_cell(ws.cell(row=current_row + 1, column=col + offset), bold=True, fill=fill, center=True)
            metric_widths[col + offset] = 14

        comparison_start_col = col + 3
        if extra_columns:
            run_start = comparison_start_col
            run_source = extra_columns[0].source_header
            for offset, comparison_column in enumerate(extra_columns):
                target_col = comparison_start_col + offset
                if comparison_column.source_header != run_source:
                    ws.merge_cells(
                        start_row=current_row,
                        start_column=run_start,
                        end_row=current_row,
                        end_column=target_col - 1,
                    )
                    ws.cell(row=current_row, column=run_start, value=run_source)
                    style_cell(ws.cell(row=current_row, column=run_start), bold=True, fill=COMPARISON_HEADER_FILL, center=True)
                    run_start = target_col
                    run_source = comparison_column.source_header

                ws.cell(row=current_row + 1, column=target_col, value=comparison_column.metric_label)
                style_cell(
                    ws.cell(row=current_row + 1, column=target_col),
                    bold=True,
                    fill=COMPARISON_SUBHEADER_FILL,
                    center=True,
                )
                ws.cell(row=current_row + 1, column=target_col).comment = Comment(
                    f"Источник: {comparison_column.source_header}\nФайл: {comparison_column.file_name}",
                    "app.py",
                )
                metric_widths[target_col] = 18

            last_comp_col = comparison_start_col + len(extra_columns) - 1
            ws.merge_cells(
                start_row=current_row,
                start_column=run_start,
                end_row=current_row,
                end_column=last_comp_col,
            )
            ws.cell(row=current_row, column=run_start, value=run_source)
            style_cell(ws.cell(row=current_row, column=run_start), bold=True, fill=COMPARISON_HEADER_FILL, center=True)

        col += 3 + len(extra_columns)
        if metric_index in group_breaks:
            style_separator_cell(ws.cell(row=current_row, column=col))
            style_separator_cell(ws.cell(row=current_row + 1, column=col))
            metric_widths[col] = 3
            col += 1

    data_start = current_row + 2
    row_counter = 0
    for item in rows:
        excel_row = data_start + row_counter
        ws.cell(row=excel_row, column=1, value=item["name"])
        ws.cell(row=excel_row, column=2, value=item["row_label"])
        ws.cell(row=excel_row, column=3, value=item["mo_oktmo"])
        ws.cell(row=excel_row, column=4, value=item["settlement_oktmo"])

        fill = None
        bold = False
        if item["row_kind"] == "total":
            fill = TOTAL_FILL
            bold = True
        elif item["row_kind"] in {"summary_total", "detail_total"}:
            fill = SUBHEADER_FILL
            bold = True
        elif item["row_kind"] in {"detail_reference_only", "note"}:
            fill = NOTE_FILL
        elif item["row_kind"] == "control":
            fill = CONTROL_FILL
        elif item["row_kind"] == "summary":
            fill = SUMMARY_FILL

        if item.get("style_hint") == "inactive":
            fill = INACTIVE_SUMMARY_FILL
        elif item["row_kind"] == "detail" and metrics_are_all_placeholders(item["metrics"]):
            fill = MUTED_FILL

        style_cell(ws.cell(row=excel_row, column=1), bold=bold, fill=fill)
        style_cell(ws.cell(row=excel_row, column=2), bold=bold, fill=fill, center=True)
        style_cell(ws.cell(row=excel_row, column=3), bold=bold, fill=fill, center=True)
        style_cell(ws.cell(row=excel_row, column=4), bold=bold, fill=fill, center=True)

        col = 5
        for idx, metric in enumerate(metrics, start=1):
            values = item["metrics"][f"m{idx - 1}"]
            extra_columns = (comparison_columns_by_metric or {}).get(metric_to_ref_key(metric), [])
            ws.cell(row=excel_row, column=col, value=values["base"])
            ws.cell(row=excel_row, column=col + 1, value=values["report"])
            ws.cell(row=excel_row, column=col + 2, value=values["diff"])
            style_value_cell(ws.cell(row=excel_row, column=col), values["base"], bold=bold, fill=fill)
            style_value_cell(ws.cell(row=excel_row, column=col + 1), values["report"], bold=bold, fill=fill)
            style_diff_value_cell(ws.cell(row=excel_row, column=col + 2), values["diff"], bold=bold, fallback_fill=fill)
            extra_col_start = col + 3
            for extra_offset, comparison_column in enumerate(extra_columns):
                comparison_value = values.get(comparison_column.id, "")
                ws.cell(row=excel_row, column=extra_col_start + extra_offset, value=comparison_value)
                style_value_cell(
                    ws.cell(row=excel_row, column=extra_col_start + extra_offset),
                    comparison_value,
                    bold=bold,
                    fill=fill,
                    comparison=True,
                )
            col += 3 + len(extra_columns)
            if idx in group_breaks:
                style_separator_cell(ws.cell(row=excel_row, column=col))
                metric_widths.setdefault(col, 3)
                col += 1

        row_counter += 1

    auto_width(ws, metric_widths)
    return data_start + row_counter - 1


def build_workbook(
    selected_mos: List[dict],
    base_year: int,
    report_year: int,
    mo_type_codes: List[str],
    base_agg: PBDAggregator,
    report_agg: PBDAggregator,
    oktmo3_df: pd.DataFrame,
    sopr_agg: Optional[SoprAggregator] = None,
    comparison_columns_by_section: Optional[Dict[int, Dict[str, List[ComparisonValueColumn]]]] = None,
) -> bytes:
    """Создание итоговой Excel-книги с нуля."""
    wb = Workbook()
    wb.remove(wb.active)

    section_definitions = [
        ("Раздел 1. Территория", SECTION_1_METRICS),
        ("Раздел 2. Объекты бытового обслуживания", SECTION_2_METRICS),
        ("Раздел 3. Спортивные сооружения", SECTION_3_METRICS),
        ("Раздел 4. Коммунальная сфера", SECTION_4_METRICS),
        ("Раздел 5. Организации здравоохранения", SECTION_5_METRICS),
        ("Раздел 6. Почтовая и телефонная связь", SECTION_6_METRICS),
    ]

    multiple_mo = len(selected_mos) > 1
    comparison_columns_by_section = comparison_columns_by_section or {}
    for mo in selected_mos:
        settlements = build_settlement_items(oktmo3_df, mo["oktmo"])
        for idx, (section_title, metrics) in enumerate(section_definitions, start=1):
            section_comparison = comparison_columns_by_section.get(idx, {})
            if multiple_mo:
                sheet_name = make_section_sheet_name(mo["name"], idx)
            else:
                sheet_name = f"Раздел {idx}"

            ws = wb.create_sheet(title=sheet_name)
            if idx == 1:
                write_section1_sheet(
                    ws,
                    mo=mo,
                    oktmo3_df=oktmo3_df,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    base_year=base_year,
                    report_year=report_year,
                    comparison_columns_by_metric=section_comparison,
                )
            elif idx == 2:
                write_section2_sheet(
                    ws,
                    mo=mo,
                    oktmo3_df=oktmo3_df,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    base_year=base_year,
                    report_year=report_year,
                    comparison_columns_by_metric=section_comparison,
                )
            elif idx == 3:
                write_section3_sheet(
                    ws,
                    mo=mo,
                    oktmo3_df=oktmo3_df,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    base_year=base_year,
                    report_year=report_year,
                    comparison_columns_by_metric=section_comparison,
                )
            elif idx == 4:
                write_section4_sheet(
                    ws,
                    mo=mo,
                    oktmo3_df=oktmo3_df,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    base_year=base_year,
                    report_year=report_year,
                    sopr_agg=sopr_agg,
                    comparison_columns_by_metric=section_comparison,
                )
            elif idx == 5:
                write_section5_sheet(
                    ws,
                    mo=mo,
                    oktmo3_df=oktmo3_df,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    base_year=base_year,
                    report_year=report_year,
                    comparison_columns_by_metric=section_comparison,
                )
            elif idx == 6:
                write_section6_sheet(
                    ws,
                    mo=mo,
                    oktmo3_df=oktmo3_df,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    base_year=base_year,
                    report_year=report_year,
                    comparison_columns_by_metric=section_comparison,
                )
            else:
                layout_options = SECTION_LAYOUT_OPTIONS.get(
                    idx,
                    {"include_detail_rows": True, "include_settlement_control": True, "detail_mode": "full"},
                )
                start_row = start_section_sheet(ws, section_title, mo["name"], mo["okpo"], mo["oktmo"], mo["district_code"])
                rows = build_summary_rows(
                    mo_row=pd.Series(mo),
                    settlements=settlements,
                    metrics=metrics,
                    mo_type_codes=mo_type_codes,
                    base_agg=base_agg,
                    report_agg=report_agg,
                    include_detail_rows=layout_options["include_detail_rows"],
                    include_settlement_control=layout_options["include_settlement_control"],
                    detail_mode=layout_options["detail_mode"],
                )
                write_section_table(ws, start_row, metrics, rows, base_year, report_year)

    validate_generated_workbook_object(
        wb,
        selected_mos=selected_mos,
        base_year=base_year,
        report_year=report_year,
        oktmo3_df=oktmo3_df,
        base_agg=base_agg,
        report_agg=report_agg,
        sopr_agg=sopr_agg,
        comparison_columns_by_section=comparison_columns_by_section,
    )

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


# ============================================================
# Streamlit-интерфейс
# ============================================================

def sidebar_help() -> None:
    """Информация в боковой панели."""
    st.sidebar.title("Инструкция")
    st.sidebar.markdown(
        """
        **Кратко:**

        Полная пошаговая инструкция открывается первой в основном окне режима
        **«Динамика (основная таблица)»**.

        Здесь, в боковой панели, размещена только краткая памятка:

        1. Загрузите ПБД минимум за два разных года.
        2. Проверьте наличие справочников `МО.xlsx` и `октмо3.xlsx`.
        3. При необходимости загрузите сравнительные таблицы.
        4. Выберите годы и нужные муниципальные образования.
        5. Нажмите **«Сгенерировать динамику»** и скачайте готовый файл.
        """
    )

    doc_bytes = download_local_file(LOCAL_DOC_PATH)
    if doc_bytes:
        st.sidebar.download_button(
            "Скачать основной документ",
            data=doc_bytes,
            file_name=LOCAL_DOC_PATH,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            width="stretch",
        )
    else:
        st.sidebar.caption("Файл «Основной документ» не найден рядом с программой")


def get_reference_file_state(uploaded_file, local_path: str) -> ReferenceFileState:
    """Определение активного файла справочника: пользовательский или локальный."""
    if uploaded_file is not None:
        return ReferenceFileState(uploaded_file.name, uploaded_file.getvalue(), "загружен пользователем")
    local_bytes = download_local_file(local_path)
    if local_bytes is not None:
        return ReferenceFileState(Path(local_path).name, local_bytes, "локальный по умолчанию")
    return ReferenceFileState(Path(local_path).name, None, "не найден")


def collect_pbd_uploads(uploaded_files) -> Tuple[Dict[int, pd.DataFrame], pd.DataFrame]:
    """Чтение всех ПБД и объединение по распознанным годам."""
    grouped: Dict[int, List[pd.DataFrame]] = {}
    status_rows: List[dict] = []

    for uploaded in uploaded_files or []:
        try:
            df = read_excel_first_sheet_cached(uploaded.getvalue())
            year, comment = infer_year_from_df(df, uploaded.name)
            status_rows.append(
                {
                    "Имя файла": uploaded.name,
                    "Распознанный год": year if year is not None else "—",
                    "Строк": len(df),
                    "Статус": "✅ Готово" if year is not None else "❌ Не распознан год",
                    "Комментарий": comment,
                }
            )
            if year is not None:
                grouped.setdefault(year, []).append(df)
        except Exception as exc:
            status_rows.append(
                {
                    "Имя файла": uploaded.name,
                    "Распознанный год": "—",
                    "Строк": "—",
                    "Статус": "❌ Ошибка чтения",
                    "Комментарий": str(exc),
                }
            )

    merged = {
        year: pd.concat(frames, ignore_index=True) if len(frames) > 1 else frames[0]
        for year, frames in grouped.items()
    }
    return merged, pd.DataFrame(status_rows)


def render_reference_status(ref_states: List[ReferenceFileState]) -> None:
    """Таблица состояния справочников."""
    table = pd.DataFrame(
        [
            {
                "Справочник": state.name,
                "Статус": "✅" if state.bytes_data else "❌",
                "Источник": state.source_label,
            }
            for state in ref_states
        ]
    )
    st.dataframe(display_safe_dataframe(table), hide_index=True, width="stretch")


def render_main_mode_instruction() -> None:
    """Полная инструкция по работе с основным режимом приложения."""
    with st.expander("Подробная инструкция по работе с приложением", expanded=True):
        st.markdown(
            """
            ### Назначение приложения

            Это приложение предназначено для **строгого формирования динамики ОКПО по муниципальным образованиям**
            на основе **официальных файлов ПБД** и обязательных справочников.

            В результате работы формируется итоговый Excel-файл, в котором:

            - сравниваются данные **базового** и **отчётного** года;
            - рассчитываются изменения по разделам;
            - при наличии добавляются данные из **сравнительных таблиц**;
            - сохраняется логика строгой методологической проверки исходных данных.

            ---

            ### Что нужно подготовить до начала работы

            Перед запуском формирования убедитесь, что у вас готовы следующие файлы:

            #### 1. Файлы ПБД
            Нужно загрузить **минимум два файла ПБД за разные годы**.

            Рекомендации:

            - загружайте файлы в формате `xlsx`, `xlsm` или `xls`;
            - можно загрузить сразу несколько файлов;
            - если по одному году есть несколько частей, приложение попытается объединить их;
            - год должен корректно распознаваться по содержимому файла или его структуре.

            #### 2. Обязательные справочники

            Для основного режима необходимы:

            - `МО.xlsx`
            - `октмо3.xlsx`

            Эти файлы могут:

            - автоматически подхватываться из папки с программой;
            - либо загружаться вручную, если нужно заменить локальные версии.

            #### 3. Дополнительные сравнительные таблицы

            Их загрузка **не обязательна**, но полезна, если нужно дополнить итоговую книгу внешними сравнительными данными
            по направлениям вроде водопровода, канализации, теплоснабжения и КХ.

            ---

            ### Пошаговый порядок работы

            #### Шаг 1. Выберите режим работы

            В левой боковой панели выберите режим:

            - **«Динамика (основная таблица)»** — основной режим формирования итогового файла;
            - **«Сравнение файлов (отдельно)»** — отдельный вспомогательный режим для сопоставления дополнительных таблиц.

            Если ваша задача — получить итоговую динамику по МО, работайте именно в режиме
            **«Динамика (основная таблица)»**.

            #### Шаг 2. Загрузите файлы ПБД

            В блоке **«1. Загрузка файлов»** добавьте все доступные файлы ПБД.

            После загрузки приложение показывает таблицу статуса, где можно увидеть:

            - имя файла;
            - распознанный год;
            - количество строк;
            - результат распознавания;
            - комментарий при ошибке или проблеме чтения.

            **Важно:** если приложение не распознало год хотя бы у части файлов, такие файлы не смогут полноценно участвовать
            в формировании динамики.

            #### Шаг 3. Проверьте или замените справочники

            Ниже находятся поля для загрузки справочников:

            - `МО.xlsx`
            - `октмо3.xlsx`

            Используйте их в двух случаях:

            - если локальные файлы отсутствуют;
            - если нужно подставить обновлённую или исправленную версию справочника.

            Затем проверьте блок **«Статус справочников»**:

            - `✅` означает, что файл найден и будет использован;
            - `❌` означает, что файл отсутствует и генерация будет невозможна.

            #### Шаг 4. При необходимости загрузите сравнительные таблицы

            В подразделе **«Сравнительные таблицы»** можно загрузить один или несколько дополнительных файлов.

            Приложение пытается автоматически определить:

            - тип таблицы;
            - год;
            - набор показателей;
            - соответствие столбцов нужным разделам итоговой книги.

            После загрузки появится блок **«Статус сравнительных таблиц»**, где можно проверить,
            какие данные были успешно распознаны.

            Если дополнительные таблицы не нужны, этот шаг можно пропустить.

            #### Шаг 5. Убедитесь, что данных достаточно для расчёта

            Для продолжения должны выполняться условия:

            - загружено **не менее двух ПБД с разными годами**;
            - доступны оба обязательных справочника;
            - справочники читаются без ошибок.

            Если хотя бы одно условие не выполнено, приложение покажет предупреждение и не перейдёт к генерации файла.

            #### Шаг 6. Настройте параметры отчёта

            В блоке **«2. Настройки отчёта»** последовательно укажите:

            1. **Базовый год** — год, с которым будет идти сравнение.
            2. **Отчётный год** — более поздний год, для которого строится динамика.
            3. **Муниципальные образования** — одно или несколько МО из справочника.

            Обратите внимание:

            - отчётный год всегда выбирается из годов, которые **позже базового**;
            - если не выбрать ни одного МО, приложение не начнёт расчёт;
            - можно формировать файл сразу по нескольким муниципальным образованиям.

            #### Шаг 7. Запустите формирование

            Нажмите кнопку **«Сгенерировать динамику»**.

            После запуска приложение поэтапно выполняет обработку и показывает ход работы:

            - подготовка ПБД базового и отчётного года;
            - строгая методологическая проверка данных;
            - создание предагрегаций для расчётов;
            - формирование списка выбранных МО;
            - обработка дополнительных сравнительных таблиц, если они были загружены;
            - генерация итоговой Excel-книги;
            - упаковка файла и подготовка к скачиванию.

            В процессе вы увидите:

            - индикатор выполнения;
            - текущий шаг обработки;
            - журнал действий;
            - предупреждения, если выявлены неблокирующие особенности данных.

            #### Шаг 8. Скачайте готовый результат

            Если обработка завершилась успешно, появится кнопка
            **«Скачать готовый файл»**.

            Итоговый файл формируется в Excel-формате и содержит листы по разделам.

            ---

            ### Что делает приложение автоматически

            Во время работы приложение автоматически:

            - считывает и объединяет загруженные ПБД;
            - распознаёт годы;
            - проверяет обязательные справочники;
            - валидирует структуру и методологическую корректность данных;
            - подбирает доступные показатели по разделам;
            - рассчитывает значения по базовому и отчётному году;
            - вычисляет отклонения;
            - оформляет итоговую книгу в Excel.

            ---

            ### В каких случаях приложение может остановить генерацию

            Формирование файла может быть заблокировано, если:

            - загружено меньше двух ПБД с разными годами;
            - отсутствует `МО.xlsx`;
            - отсутствует `октмо3.xlsx`;
            - справочники повреждены или не читаются;
            - в ПБД отсутствуют обязательные официальные разрезы, без которых итоговая таблица будет методологически некорректной.

            В таких ситуациях нужно исправить исходные файлы и повторить запуск.

            ---

            ### Полезные рекомендации

            Чтобы избежать ошибок, рекомендуется:

            - загружать только проверенные официальные файлы;
            - не смешивать случайные или промежуточные таблицы с основными ПБД;
            - перед генерацией проверять, правильно ли распознаны годы;
            - убедиться, что нужные муниципальные образования есть в справочнике `МО.xlsx`;
            - использовать сравнительные таблицы только как дополнение, а не замену официальных данных ПБД.

            ---

            ### Краткая схема работы

            **Подготовить файлы → загрузить ПБД → проверить справочники → при необходимости добавить сравнительные таблицы → выбрать годы → выбрать МО → нажать «Сгенерировать динамику» → скачать готовый Excel-файл.**
            """
        )

def render_standalone_comparison_mode() -> None:
    st.header("Сравнение дополнительных таблиц")

    st.info(
        "Этот модуль отдельно сравнивает доп. таблицы между собой. "
        "Сопоставление идёт не по позиции столбца, а по распознанному типу таблицы, "
        "уровню охвата (всего/города/село/регион), показателю и названию строки."
    )

    local_comparison_catalog = discover_local_comparison_files()
    local_comparison_option_map = build_local_comparison_option_map(local_comparison_catalog)

    if local_comparison_option_map:
        with st.expander("Локальные сравнительные таблицы из папок данных", expanded=True):
            selected_local_options = st.multiselect(
                "Выберите локальные файлы для отдельного сравнения",
                options=list(local_comparison_option_map.keys()),
                default=[],
                help="Можно сравнивать локальные файлы, загруженные вручную файлы или обе группы вместе.",
            )
    else:
        selected_local_options = []

    uploaded_files = st.file_uploader(
        "Загрузите файлы таблиц для сравнения",
        type=["xlsx", "xlsm", "xls"],
        accept_multiple_files=True,
        key="standalone_files_many",
    )

    comparison_sources = build_comparison_sources(
        uploaded_files,
        selected_local_options,
        local_comparison_option_map,
    )

    if len(comparison_sources) < 2:
        st.warning("Для отдельного сравнения выберите минимум два файла: из локальных папок, через загрузку или комбинированно.")
        return

    try:
        parsed_columns, status_df = collect_parsed_comparison_columns(comparison_sources)
        reports = build_standalone_comparison_reports(parsed_columns)

        st.write("Распознанные файлы:")
        st.dataframe(display_safe_dataframe(status_df), hide_index=True, width="stretch")

        if not reports:
            st.warning(
                "Файлы распознаны, но не найдено ни одной группы, где доступны хотя бы два года для одного типа таблицы."
            )
            return

        selected_report = st.selectbox("Группа сравнения", options=list(reports.keys()))

        st.success("Сравнение готово")
        st.dataframe(reports[selected_report], hide_index=True, width="stretch")

        workbook_bytes = build_standalone_comparison_workbook(reports, status_df)
        years = sorted({str(column.year) for column in parsed_columns if column.year is not None})
        file_years = "_".join(years) if years else "сравнение"

        st.download_button(
            "Скачать файл со сравнением",
            data=workbook_bytes,
            file_name=f"сравнение_{file_years}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    except Exception as exc:
        st.error(f"Ошибка при сравнении файлов: {exc}")

def main() -> None:
    st.set_page_config(page_title=APP_TITLE, layout="wide")
    st.title(APP_TITLE)

    mode = st.sidebar.selectbox(
        "Режим работы",
        [
            "Динамика (основная таблица)",
            "Сравнение файлов (отдельно)",
        ],
    )

    if mode == "Сравнение файлов (отдельно)":
        render_standalone_comparison_mode()
        return

    render_main_mode_instruction()
    st.caption("Приложение для строгого формирования динамики ОКПО по МО только по официальным данным.")
    sidebar_help()

    with st.container(border=True):
        st.subheader("1. Загрузка файлов")
        pbd_files = st.file_uploader(
            "Загрузите все файлы ПБД за разные годы (можно сразу 3–5 файлов)",
            type=["xlsx", "xlsm", "xls"],
            accept_multiple_files=True,
        )

        col1, col2 = st.columns(2)
        with col1:
            mo_uploaded = st.file_uploader("МО.xlsx", type=["xlsx", "xlsm", "xls"], key="mo")
        with col2:
            oktmo3_uploaded = st.file_uploader("октмо3.xlsx", type=["xlsx", "xlsm", "xls"], key="oktmo3")

        st.markdown("#### Сравнительные таблицы")
        comparison_files = st.file_uploader(
            "Загрузите один или несколько файлов со сравнительными таблицами",
            type=["xlsx", "xlsm", "xls"],
            accept_multiple_files=True,
            key="comparison_tables",
            help="Например: водопровод, канализация, ТЕП, КХ. Приложение само определит тип, год и добавит новые столбцы в итоговую таблицу.",
        )

    merged_pbd, status_df = collect_pbd_uploads(pbd_files)
    local_comparison_catalog = discover_local_comparison_files()
    local_comparison_option_map = build_local_comparison_option_map(local_comparison_catalog)
    comparison_sources = build_comparison_sources(
        comparison_files,
        [],
        local_comparison_option_map,
    )
    comparison_columns_by_section, comparison_status_df = collect_comparison_uploads(comparison_sources)
    if status_df.empty:
        st.info("Файлы ПБД пока не загружены.")
    else:
        st.dataframe(display_safe_dataframe(status_df), hide_index=True, width="stretch")

    if not comparison_status_df.empty:
        with st.expander("Статус сравнительных таблиц", expanded=True):
            st.dataframe(display_safe_dataframe(comparison_status_df), hide_index=True, width="stretch")

    mo_state = get_reference_file_state(mo_uploaded, LOCAL_MO_PATH)
    oktmo3_state = get_reference_file_state(oktmo3_uploaded, LOCAL_OKTMO3_PATH)

    with st.expander("Статус справочников", expanded=True):
        render_reference_status([mo_state, oktmo3_state])

    if len(merged_pbd) < 2:
        st.warning("Для расчёта динамики загрузите минимум два ПБД с разными годами.")
        return
    if not (mo_state.bytes_data and oktmo3_state.bytes_data):
        st.warning("Не найдены обязательные справочники МО.xlsx или октмо3.xlsx.")
        return

    try:
        mo_df = normalize_mo_dataframe(read_excel_first_sheet_cached(mo_state.bytes_data))
        oktmo3_df = normalize_oktmo3_dataframe(read_excel_first_sheet_cached(oktmo3_state.bytes_data))
        validate_mo_reference_dataframe(mo_df)
        validate_oktmo3_reference_dataframe(oktmo3_df)
    except Exception as exc:
        st.error(f"Ошибка чтения справочников: {exc}")
        return

    years = sorted(merged_pbd.keys())
    default_base = years[-2]
    default_report = years[-1]

    with st.container(border=True):
        st.subheader("2. Настройки отчёта")
        left, right = st.columns(2)
        with left:
            base_year = st.selectbox("Базовый год", options=years, index=years.index(default_base))
        report_options = [year for year in years if year > base_year]
        with right:
            report_year = st.selectbox("Отчётный год", options=report_options, index=len(report_options) - 1)

        selected_mos_display = st.multiselect(
            "Муниципальные образования",
            options=mo_df["display"].tolist(),
            default=mo_df["display"].tolist()[:1],
            placeholder="Выберите одно или несколько МО",
        )

    if not selected_mos_display:
        st.info("Выберите хотя бы одно муниципальное образование.")
        return

    selected_mos_df = mo_df[mo_df["display"].isin(selected_mos_display)].copy()
    selected_mos = selected_mos_df.to_dict("records")

    if not st.button("Сгенерировать динамику", type="primary", width="stretch"):
        return

    progress = st.progress(0)
    status_placeholder = st.empty()
    warning_placeholder = st.empty()
    log_placeholder = st.empty()
    logs: List[str] = []

    has_comparison_sources = bool(comparison_sources)
    total_steps = 9 if has_comparison_sources else 8

    def log(message: str, step: int, total_steps_param: Optional[int] = None) -> None:
        total = total_steps if total_steps_param is None else total_steps_param
        logs.append(message)
        status_placeholder.info(message)
        log_placeholder.code("\n".join(logs), language="text")
        progress.progress(step / total)

    try:
        log(f"Шаг 1/{total_steps}. Подготовка ПБД базового и отчётного года...", 1)
        base_df = normalize_pbd_dataframe(merged_pbd[base_year])
        report_df = normalize_pbd_dataframe(merged_pbd[report_year])
        logs.append(f"Базовый год {base_year}: {len(base_df):,} строк".replace(",", " "))
        logs.append(f"Отчётный год {report_year}: {len(report_df):,} строк".replace(",", " "))
        log_placeholder.code("\n".join(logs), language="text")

        log(f"Шаг 2/{total_steps}. Строгая методологическая валидация ПБД...", 2)
        mo_type_codes, methodology_warnings = validate_pbd_methodology(base_df, report_df)
        logs.append("Коды типов муниципального образования: " + ", ".join(mo_type_codes))
        if methodology_warnings:
            warning_text = (
                "В ПБД обнаружены особенности, которые не блокируют генерацию отчёта:\n\n"
                + "\n\n".join(f"• {message}" for message in methodology_warnings)
            )
            warning_placeholder.warning(warning_text)
            logs.append("Обнаружены неблокирующие предупреждения методологической проверки разделов 2/3/4. Генерация отчёта продолжена.")
        log_placeholder.code("\n".join(logs), language="text")

        log(f"Шаг 3/{total_steps}. Создание предагрегаций для быстрых расчётов...", 3)
        base_agg = PBDAggregator(base_df)
        report_agg = PBDAggregator(report_df)

        log(f"Шаг 4/{total_steps}. Формирование списка выбранных муниципальных образований...", 4)
        for mo in selected_mos:
            logs.append(f"• {mo['name']} (ОКПО {mo['okpo']}, ОКТМО {mo['oktmo']})")
        log_placeholder.code("\n".join(logs), language="text")

        current_step = 5
        if not has_comparison_sources:
            logs.append("Сравнительные таблицы не загружены — выгрузка будет сформирована только по ПБД.")
            log_placeholder.code("\n".join(logs), language="text")
        else:
            log(f"Шаг 5/{total_steps}. Подготовка сравнительных таблиц...", 5)
            loaded_columns = sum(
                len(columns)
                for metric_map in comparison_columns_by_section.values()
                for columns in metric_map.values()
            )
            logs.append(f"Распознано дополнительных сравнительных столбцов: {loaded_columns}")
            log_placeholder.code("\n".join(logs), language="text")
            current_step = 6

        log(f"Шаг {current_step}/{total_steps}. Генерация итоговой книги...", current_step)
        excel_bytes = build_workbook(
            selected_mos=selected_mos,
            base_year=base_year,
            report_year=report_year,
            mo_type_codes=mo_type_codes,
            base_agg=base_agg,
            report_agg=report_agg,
            oktmo3_df=oktmo3_df,
            comparison_columns_by_section=comparison_columns_by_section,
        )

        log(f"Шаг {current_step + 1}/{total_steps}. Применение форматирования и упаковка файла...", current_step + 1)
        output_name = f"Динамика_ОКПО_МО_{report_year}_{base_year}.xlsx"

        log(f"Шаг {current_step + 2}/{total_steps}. Подготовка файла к скачиванию...", current_step + 2)
        st.success("Файл успешно сформирован.")

        log(f"Шаг {current_step + 3}/{total_steps}. Готово.", current_step + 3)
        st.download_button(
            "Скачать готовый файл",
            data=excel_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    except Exception as exc:
        st.error("Во время генерации произошла ошибка.")
        st.exception(exc)


if __name__ == "__main__":
    main()
























