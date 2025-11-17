import sys
import argparse
import datetime as dt
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference, Series

# ----------------- CONFIG -----------------
# Hour ranges for 19:00–07:00
HOUR_LABELS = [
    "19:00–20:00",
    "20:00–21:00",
    "21:00–22:00",
    "22:00–23:00",
    "23:00–00:00",
    "00:00–01:00",
    "01:00–02:00",
    "02:00–03:00",
    "03:00–04:00",
    "04:00–05:00",
    "05:00–06:00",
    "06:00–07:00",
]

# Fields per hour: trains, aps, switches, ccus, spec (specialist devices)
FLEET_HOURLY = {
    "OTU": {
        "19:00–20:00": {"trains": 7,  "aps": 21, "switches": 21, "ccus": 7,  "spec": 0},
        "20:00–21:00": {"trains": 8,  "aps": 24, "switches": 24, "ccus": 8,  "spec": 0},
        "21:00–22:00": {"trains": 4,  "aps": 12, "switches": 12, "ccus": 4,  "spec": 0},
        "22:00–23:00": {"trains": 1,  "aps": 3,  "switches": 3,  "ccus": 1,  "spec": 0},
        "23:00–00:00": {"trains": 0,  "aps": 0,  "switches": 0,  "ccus": 0,  "spec": 0},
        "00:00–01:00": {"trains": 5,  "aps": 15, "switches": 15, "ccus": 5,  "spec": 0},
        "01:00–02:00": {"trains": 3,  "aps": 9,  "switches": 9,  "ccus": 3,  "spec": 0},
        "02:00–03:00": {"trains": 3,  "aps": 9,  "switches": 9,  "ccus": 3,  "spec": 0},
        "03:00–04:00": {"trains": 6,  "aps": 18, "switches": 18, "ccus": 6,  "spec": 0},
        "04:00–05:00": {"trains": 9,  "aps": 27, "switches": 27, "ccus": 9,  "spec": 0},
        "05:00–06:00": {"trains": 14, "aps": 42, "switches": 42, "ccus": 14, "spec": 0},
        "06:00–07:00": {"trains": 22, "aps": 66, "switches": 66, "ccus": 22, "spec": 0},
    },
    "Vy": {
        "19:00–20:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "20:00–21:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "21:00–22:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "22:00–23:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "23:00–00:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "00:00–01:00": {"trains": 1, "aps": 4, "switches": 3, "ccus": 1, "spec": 1},
        "01:00–02:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "02:00–03:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "03:00–04:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "04:00–05:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "05:00–06:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "06:00–07:00": {"trains": 2, "aps": 8, "switches": 6, "ccus": 2, "spec": 2},
    },
    "DSB": {
        "19:00–20:00": {"trains": 1, "aps": 4, "switches": 4, "ccus": 1, "spec": 0},
        "20:00–21:00": {"trains": 1, "aps": 4, "switches": 4, "ccus": 1, "spec": 0},
        "21:00–22:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "22:00–23:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "23:00–00:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "00:00–01:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "01:00–02:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "02:00–03:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "03:00–04:00": {"trains": 1, "aps": 4, "switches": 4, "ccus": 1, "spec": 0},
        "04:00–05:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "05:00–06:00": {"trains": 2, "aps": 8, "switches": 8, "ccus": 2, "spec": 0},
        "06:00–07:00": {"trains": 3, "aps": 12, "switches": 12, "ccus": 3, "spec": 0},
    },
    "OEBB": {  # core dataset you gave earlier
        "19:00–20:00": {"trains": 71, "aps": 291, "switches": 295, "ccus": 71, "spec": 0},
        "20:00–21:00": {"trains": 78, "aps": 350, "switches": 380, "ccus": 78, "spec": 0},
        "21:00–22:00": {"trains": 70, "aps": 319, "switches": 368, "ccus": 70, "spec": 0},
        "22:00–23:00": {"trains": 58, "aps": 246, "switches": 258, "ccus": 58, "spec": 0},
        "23:00–00:00": {"trains": 30, "aps": 110, "switches": 87,  "ccus": 30, "spec": 0},
        "00:00–01:00": {"trains": 66, "aps": 238, "switches": 186, "ccus": 66, "spec": 0},
        "01:00–02:00": {"trains": 56, "aps": 194, "switches": 134, "ccus": 56, "spec": 0},
        "02:00–03:00": {"trains": 50, "aps": 174, "switches": 122, "ccus": 50, "spec": 0},
        "03:00–04:00": {"trains": 41, "aps": 148, "switches": 116, "ccus": 41, "spec": 0},
        "04:00–05:00": {"trains": 44, "aps": 159, "switches": 125, "ccus": 44, "spec": 0},
        "05:00–06:00": {"trains": 46, "aps": 161, "switches": 115, "ccus": 46, "spec": 0},
        "06:00–07:00": {"trains": 41, "aps": 151, "switches": 125, "ccus": 41, "spec": 0},
    },

    # OEBB Alpin – 1 CCU, 1 Switch, 3 APs per train
    "OEBB Alpin": {
        "19:00–20:00": {"trains": 1, "aps": 3,  "switches": 1, "ccus": 1, "spec": 0},
        "20:00–21:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "21:00–22:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "22:00–23:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "23:00–00:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "00:00–01:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "01:00–02:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "02:00–03:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "03:00–04:00": {"trains": 0, "aps": 0,  "switches": 0, "ccus": 0, "spec": 0},
        "04:00–05:00": {"trains": 3, "aps": 9,  "switches": 3, "ccus": 3, "spec": 0},
        "05:00–06:00": {"trains": 4, "aps": 12, "switches": 4, "ccus": 4, "spec": 0},
        "06:00–07:00": {"trains": 5, "aps": 15, "switches": 5, "ccus": 5, "spec": 0},
    },

    # DML West – 1 CCU, 2 Switches, 4 APs per train
    "DML West": {
        "19:00–20:00": {"trains": 22, "aps": 88,  "switches": 44, "ccus": 22, "spec": 0},
        "20:00–21:00": {"trains": 14, "aps": 56,  "switches": 28, "ccus": 14, "spec": 0},
        "21:00–22:00": {"trains": 13, "aps": 52,  "switches": 26, "ccus": 13, "spec": 0},
        "22:00–23:00": {"trains": 14, "aps": 56,  "switches": 28, "ccus": 14, "spec": 0},
        "23:00–00:00": {"trains": 14, "aps": 56,  "switches": 28, "ccus": 14, "spec": 0},
        "00:00–01:00": {"trains": 18, "aps": 72,  "switches": 36, "ccus": 18, "spec": 0},
        "01:00–02:00": {"trains": 4,  "aps": 16,  "switches": 8,  "ccus": 4,  "spec": 0},
        "02:00–03:00": {"trains": 0,  "aps": 0,   "switches": 0,  "ccus": 0,  "spec": 0},
        "03:00–04:00": {"trains": 1,  "aps": 4,   "switches": 2,  "ccus": 1,  "spec": 0},
        "04:00–05:00": {"trains": 12, "aps": 48,  "switches": 24, "ccus": 12, "spec": 0},
        "05:00–06:00": {"trains": 33, "aps": 132, "switches": 66, "ccus": 33, "spec": 0},
        "06:00–07:00": {"trains": 27, "aps": 108, "switches": 54, "ccus": 27, "spec": 0},
    },

    # OEBB Luna – 1 CCU, 2 Switches, 3 APs per train
    "OEBB Luna": {
        "19:00–20:00": {"trains": 1, "aps": 3,  "switches": 2,  "ccus": 1, "spec": 0},
        "20:00–21:00": {"trains": 3, "aps": 9,  "switches": 6,  "ccus": 3, "spec": 0},
        "21:00–22:00": {"trains": 6, "aps": 18, "switches": 12, "ccus": 6, "spec": 0},
        "22:00–23:00": {"trains": 7, "aps": 21, "switches": 14, "ccus": 7, "spec": 0},
        "23:00–00:00": {"trains": 8, "aps": 24, "switches": 16, "ccus": 8, "spec": 0},
        "00:00–01:00": {"trains": 8, "aps": 24, "switches": 16, "ccus": 8, "spec": 0},
        "01:00–02:00": {"trains": 8, "aps": 24, "switches": 16, "ccus": 8, "spec": 0},
        "02:00–03:00": {"trains": 8, "aps": 24, "switches": 16, "ccus": 8, "spec": 0},
        "03:00–04:00": {"trains": 8, "aps": 24, "switches": 16, "ccus": 8, "spec": 0},
        "04:00–05:00": {"trains": 9, "aps": 27, "switches": 18, "ccus": 9, "spec": 0},
        "05:00–06:00": {"trains": 9, "aps": 27, "switches": 18, "ccus": 9, "spec": 0},
        "06:00–07:00": {"trains": 9, "aps": 27, "switches": 18, "ccus": 9, "spec": 0},
    },

    # OEBB DANI – 2 CCUs, 18 Switches, 18 APs per train
    "OEBB DANI": {
        "19:00–20:00": {"trains": 4, "aps": 72,  "switches": 72,  "ccus": 8,  "spec": 0},
        "20:00–21:00": {"trains": 7, "aps": 126, "switches": 126, "ccus": 14, "spec": 0},
        "21:00–22:00": {"trains": 5, "aps": 90,  "switches": 90,  "ccus": 10, "spec": 0},
        "22:00–23:00": {"trains": 5, "aps": 90,  "switches": 90,  "ccus": 10, "spec": 0},
        "23:00–00:00": {"trains": 4, "aps": 72,  "switches": 72,  "ccus": 8,  "spec": 0},
        "00:00–01:00": {"trains": 4, "aps": 72,  "switches": 72,  "ccus": 8,  "spec": 0},
        "01:00–02:00": {"trains": 6, "aps": 108, "switches": 108, "ccus": 12, "spec": 0},
        "02:00–03:00": {"trains": 6, "aps": 108, "switches": 108, "ccus": 12, "spec": 0},
        "03:00–04:00": {"trains": 6, "aps": 108, "switches": 108, "ccus": 12, "spec": 0},
        "04:00–05:00": {"trains": 9, "aps": 162, "switches": 162, "ccus": 18, "spec": 0},
        "05:00–06:00": {"trains": 9, "aps": 162, "switches": 162, "ccus": 18, "spec": 0},
        "06:00–07:00": {"trains": 9, "aps": 162, "switches": 162, "ccus": 18, "spec": 0},
    },

        "Caltrain": {
        "19:00–20:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "20:00–21:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "21:00–22:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "22:00–23:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "23:00–00:00": {"trains": 1, "aps": 14, "switches": 7, "ccus": 1, "spec": 0},
        "00:00–01:00": {"trains": 4, "aps": 56, "switches": 28, "ccus": 4, "spec": 0},
        "01:00–02:00": {"trains": 7, "aps": 98, "switches": 49, "ccus": 7, "spec": 0},
        "02:00–03:00": {"trains": 7, "aps": 98, "switches": 49, "ccus": 7, "spec": 0},
        "03:00–04:00": {"trains": 6, "aps": 84, "switches": 42, "ccus": 6, "spec": 0},
        "04:00–05:00": {"trains": 5, "aps": 70, "switches": 35, "ccus": 5, "spec": 0},
        "05:00–06:00": {"trains": 5, "aps": 70, "switches": 35, "ccus": 5, "spec": 0},
        "06:00–07:00": {"trains": 3, "aps": 42, "switches": 21, "ccus": 3, "spec": 0},
    },

    "MLX": {
        "19:00–20:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "20:00–21:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "21:00–22:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "22:00–23:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "23:00–00:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "00:00–01:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "01:00–02:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "02:00–03:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "03:00–04:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "04:00–05:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "05:00–06:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
        "06:00–07:00": {"trains": 5, "aps": 13, "switches": 0, "ccus": 15, "spec": 0},
    },

    "ACE": {
        "19:00–20:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "20:00–21:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "21:00–22:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "22:00–23:00": {"trains": 1, "aps": 12, "switches": 6, "ccus": 1, "spec": 0},
        "23:00–00:00": {"trains": 2, "aps": 26, "switches": 12, "ccus": 2, "spec": 0},
        "00:00–01:00": {"trains": 3, "aps": 28, "switches": 13, "ccus": 3, "spec": 0},
        "01:00–02:00": {"trains": 5, "aps": 34, "switches": 16, "ccus": 5, "spec": 0},
        "02:00–03:00": {"trains": 4, "aps": 20, "switches": 10, "ccus": 4, "spec": 0},
        "03:00–04:00": {"trains": 3, "aps": 18, "switches": 9, "ccus": 3, "spec": 0},
        "04:00–05:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "05:00–06:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "06:00–07:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
    },

    "CCJPA": {
        "19:00–20:00": {"trains": 3, "aps": 20, "switches": 20, "ccus": 3, "spec": 0},
        "20:00–21:00": {"trains": 3, "aps": 20, "switches": 20, "ccus": 3, "spec": 0},
        "21:00–22:00": {"trains": 4, "aps": 24, "switches": 24, "ccus": 4, "spec": 0},
        "22:00–23:00": {"trains": 6, "aps": 46, "switches": 46, "ccus": 6, "spec": 0},
        "23:00–00:00": {"trains": 6, "aps": 46, "switches": 46, "ccus": 6, "spec": 0},
        "00:00–01:00": {"trains": 7, "aps": 54, "switches": 54, "ccus": 7, "spec": 0},
        "01:00–02:00": {"trains": 8, "aps": 70, "switches": 70, "ccus": 8, "spec": 0},
        "02:00–03:00": {"trains": 7, "aps": 64, "switches": 64, "ccus": 7, "spec": 0},
        "03:00–04:00": {"trains": 7, "aps": 66, "switches": 66, "ccus": 7, "spec": 0},
        "04:00–05:00": {"trains": 5, "aps": 44, "switches": 44, "ccus": 5, "spec": 0},
        "05:00–06:00": {"trains": 3, "aps": 24, "switches": 24, "ccus": 3, "spec": 0},
        "06:00–07:00": {"trains": 1, "aps": 10, "switches": 10, "ccus": 1, "spec": 0},
    },

    "VIA": {
        "19:00–20:00": {"trains": 4, "aps": 32, "switches": 16, "ccus": 4, "spec": 0},
        "20:00–21:00": {"trains": 6, "aps": 64, "switches": 32, "ccus": 6, "spec": 0},
        "21:00–22:00": {"trains": 11, "aps": 108, "switches": 54, "ccus": 11, "spec": 0},
        "22:00–23:00": {"trains": 13, "aps": 116, "switches": 58, "ccus": 13, "spec": 0},
        "23:00–00:00": {"trains": 13, "aps": 116, "switches": 58, "ccus": 13, "spec": 0},
        "00:00–01:00": {"trains": 17, "aps": 156, "switches": 78, "ccus": 17, "spec": 0},
        "01:00–02:00": {"trains": 15, "aps": 148, "switches": 74, "ccus": 15, "spec": 0},
        "02:00–03:00": {"trains": 11, "aps": 92, "switches": 46, "ccus": 11, "spec": 0},
        "03:00–04:00": {"trains": 7, "aps": 68, "switches": 34, "ccus": 7, "spec": 0},
        "04:00–05:00": {"trains": 3, "aps": 36, "switches": 18, "ccus": 3, "spec": 0},
        "05:00–06:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "06:00–07:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
    },

        "Caledonian Sleepers": {
        "19:00–20:00": {"trains": 1, "aps": 12, "switches": 24, "ccus": 2, "spec": 0},
        "20:00–21:00": {"trains": 2, "aps": 24, "switches": 48, "ccus": 4, "spec": 0},
        "21:00–22:00": {"trains": 3, "aps": 36, "switches": 72, "ccus": 6, "spec": 0},
        "22:00–23:00": {"trains": 3, "aps": 36, "switches": 72, "ccus": 6, "spec": 0},
        "23:00–00:00": {"trains": 2, "aps": 24, "switches": 48, "ccus": 4, "spec": 0},
        "00:00–01:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "01:00–02:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "02:00–03:00": {"trains": 0, "aps": 0, "switches": 0, "ccus": 0, "spec": 0},
        "03:00–04:00": {"trains": 1, "aps": 12, "switches": 24, "ccus": 2, "spec": 0},
        "04:00–05:00": {"trains": 2, "aps": 24, "switches": 48, "ccus": 4, "spec": 0},
        "05:00–06:00": {"trains": 3, "aps": 36, "switches": 72, "ccus": 6, "spec": 0},
        "06:00–07:00": {"trains": 3, "aps": 36, "switches": 72, "ccus": 6, "spec": 0},
    },

    "GWR": {
        "19:00–20:00": {"trains": 10, "aps": 80, "switches": 80, "ccus": 10, "spec": 0},
        "20:00–21:00": {"trains": 10, "aps": 80, "switches": 80, "ccus": 10, "spec": 0},
        "21:00–22:00": {"trains": 7,  "aps": 56, "switches": 56, "ccus": 7,  "spec": 0},
        "22:00–23:00": {"trains": 5,  "aps": 40, "switches": 40, "ccus": 5,  "spec": 0},
        "23:00–00:00": {"trains": 3,  "aps": 24, "switches": 24, "ccus": 3,  "spec": 0},
        "00:00–01:00": {"trains": 1,  "aps": 8,  "switches": 8,  "ccus": 1,  "spec": 0},
        "01:00–02:00": {"trains": 1,  "aps": 8,  "switches": 8,  "ccus": 1,  "spec": 0},
        "02:00–03:00": {"trains": 0,  "aps": 0,  "switches": 0,  "ccus": 0,  "spec": 0},
        "03:00–04:00": {"trains": 0,  "aps": 0,  "switches": 0,  "ccus": 0,  "spec": 0},
        "04:00–05:00": {"trains": 1,  "aps": 8,  "switches": 8,  "ccus": 1,  "spec": 0},
        "05:00–06:00": {"trains": 3,  "aps": 24, "switches": 24, "ccus": 3,  "spec": 0},
        "06:00–07:00": {"trains": 5,  "aps": 40, "switches": 40, "ccus": 5,  "spec": 0},
    },

        "NS": {
        "19:00–20:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
        "20:00–21:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
        "21:00–22:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
        "22:00–23:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
        "23:00–00:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
        "00:00–01:00": {"trains": 2, "aps": 8,  "switches": 16, "ccus": 2, "spec": 0},
        "01:00–02:00": {"trains": 2, "aps": 8,  "switches": 16, "ccus": 2, "spec": 0},
        "02:00–03:00": {"trains": 2, "aps": 8,  "switches": 16, "ccus": 2, "spec": 0},
        "03:00–04:00": {"trains": 2, "aps": 8,  "switches": 16, "ccus": 2, "spec": 0},
        "04:00–05:00": {"trains": 2, "aps": 8,  "switches": 16, "ccus": 2, "spec": 0},
        "05:00–06:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
        "06:00–07:00": {"trains": 4, "aps": 16, "switches": 32, "ccus": 4, "spec": 0},
    },



}


def build_report(report_date: dt.date):
    # report_date kept for compatibility (no weekend logic anymore)

    rows = []
    for label in HOUR_LABELS:
        active_ops = []
        vehicles = 0
        switches = 0
        aps = 0
        other = 0          # CCUs + specialist devices
        mon_systems = ""   # left blank on purpose (manual input later)

        for fleet, schedule in FLEET_HOURLY.items():
            data = schedule.get(label, None)
            if not data:
                continue

            # consider fleet "active" if anything non-zero in that hour
            if any(v != 0 for v in data.values()):
                active_ops.append(fleet)

            vehicles += data["trains"]
            aps += data["aps"]
            switches += data["switches"]
            # CCUs are NOT monitoring systems; include them in Other Devices
            other += data.get("ccus", 0) + data.get("spec", 0)

        total_devices = switches + aps + other
        rows.append({
            "Time (Hour)": label,
            "Active Operators": ", ".join(active_ops),
            "# Vehicles": vehicles,
            "# Devices (Total)": total_devices,
            "# Switches": switches,
            "# APs": aps,
            "# Other Devices": other,
            "# Monitoring Systems": mon_systems,  # blank
            "Notes": ""
        })

    # Add total row (formulas will be inserted later)
    rows.append({
        "Time (Hour)": "Total (OOH period)",
        "Active Operators": "",
        "# Vehicles": "",
        "# Devices (Total)": "",
        "# Switches": "",
        "# APs": "",
        "# Other Devices": "",
        "# Monitoring Systems": "",
        "Notes": "Totals for 19:00–07:00"
    })
    summary_df = pd.DataFrame(rows)

    # Operator / fleet summary (totals across all hours)
    op_rows = []
    for fleet, schedule in FLEET_HOURLY.items():
        total_trains = sum(h["trains"] for h in schedule.values())
        total_aps = sum(h["aps"] for h in schedule.values())
        total_switches = sum(h["switches"] for h in schedule.values())
        total_ccus = sum(h["ccus"] for h in schedule.values())
        total_spec = sum(h.get("spec", 0) for h in schedule.values())

        # CCUs + specialist = Other Devices; Monitoring Systems left blank
        op_rows.append({
            "Operator / Client": fleet,
            "Operating Hours": "19:00–07:00",
            "Monitoring System": "",
            "# Monitoring Systems": "",
            "# Vehicles": total_trains,
            "# Switches": total_switches,
            "# APs": total_aps,
            "# Other Devices": total_ccus + total_spec,
            "Included in OOH?": "",
            "Notes": "CCUs counted under Other Devices",
        })

    operator_df = pd.DataFrame(op_rows)
    return summary_df, operator_df


def format_and_save(summary_df, operator_df, out_path):
    wb = Workbook()

    # ---- Summary by Hour ----
    ws = wb.active
    ws.title = "Summary by Hour"
    for r in dataframe_to_rows(summary_df, index=False, header=True):
        ws.append(r)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A2"
    widths = {"A": 16, "B": 45, "C": 14, "D": 16, "E": 14, "F": 10, "G": 16, "H": 20, "I": 24}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    thin = Side(border_style="thin", color="D9D9D9")
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=9):
        for cell in row:
            cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
            if cell.column_letter in ("B", "I"):
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    last_row = ws.max_row
    # Totals formulas
    ws[f"C{last_row}"].value = f"=SUM(C2:C{last_row-1})"
    ws[f"D{last_row}"].value = f"=SUM(D2:D{last_row-1})"
    ws[f"E{last_row}"].value = f"=SUM(E2:E{last_row-1})"
    ws[f"F{last_row}"].value = f"=SUM(F2:F{last_row-1})"
    ws[f"G{last_row}"].value = f"=SUM(G2:G{last_row-1})"
    ws[f"H{last_row}"].value = f"=SUM(H2:H{last_row-1})"  # currently sums blanks ⇒ 0 until you fill them
    for cell in ws[last_row]:
        cell.font = Font(bold=True)

    # Conditional formatting (hour rows only)
    color_scale = ColorScaleRule(
        start_type="num", start_value=0, start_color="F2F2F2",
        mid_type="percentile", mid_value=50, mid_color="FFD966",
        end_type="percentile", end_value=90, end_color="9BC2E6"
    )
    for col in ("C", "D", "E", "F", "G", "H"):
        ws.conditional_formatting.add(f"{col}2:{col}{last_row-1}", color_scale)

    # Excel Table (exclude total row)
    table = Table(displayName="OOH_Summary", ref=f"A1:I{last_row-1}")
    style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    table.tableStyleInfo = style
    ws.add_table(table)

    # ---- Night Summary (totals/pivots) ----
    ws2 = wb.create_sheet("Night Summary")
    ws2["A1"] = "Metric"
    ws2["B1"] = "Total (19:00–07:00)"
    ws2["C1"] = "Average per Hour"
    ws2["D1"] = "Peak Hour"
    ws2["E1"] = "Peak Value"

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws2[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    metrics = [
        "# Vehicles",
        "# Devices (Total)",
        "# Switches",
        "# APs",
        "# Other Devices",
        "# Monitoring Systems"
    ]
    col_map = {
        "# Vehicles": "C",
        "# Devices (Total)": "D",
        "# Switches": "E",
        "# APs": "F",
        "# Other Devices": "G",
        "# Monitoring Systems": "H"
    }
    for i, m in enumerate(metrics, start=2):
        ws2[f"A{i}"] = m
        col_letter = col_map[m]
        ws2[f"B{i}"] = f"='Summary by Hour'!{col_letter}{last_row}"
        ws2[f"C{i}"] = f"=AVERAGE('Summary by Hour'!{col_letter}2:{col_letter}{last_row-1})"
        ws2[f"E{i}"] = f"=MAX('Summary by Hour'!{col_letter}2:{col_letter}{last_row-1})"
        ws2[f"D{i}"] = (
            f"=INDEX('Summary by Hour'!$A$2:$A${last_row-1}, "
            f"MATCH(E{i}, 'Summary by Hour'!{col_letter}2:{col_letter}{last_row-1}, 0))"
        )

    thin = Side(border_style="thin", color="D9D9D9")
    for row in ws2.iter_rows(min_row=1, max_row=7, min_col=1, max_col=5):
        for cell in row:
            cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 24
    ws2.column_dimensions["C"].width = 20
    ws2.column_dimensions["D"].width = 16
    ws2.column_dimensions["E"].width = 12

    # ---- Operator / Client Summary sheet ----
    ws3 = wb.create_sheet("Operator Summary")
    for r in dataframe_to_rows(operator_df, index=False, header=True):
        ws3.append(r)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in ws3[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for col in range(1, ws3.max_column + 1):
        ws3.column_dimensions[chr(64 + col)].width = 18

    for row in ws3.iter_rows(min_row=1, max_row=ws3.max_row, min_col=1, max_col=ws3.max_column):
        for cell in row:
            cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
            cell.alignment = Alignment(wrap_text=True, vertical="top")

    # ---- Chart on Summary by Hour ----
    chart = BarChart()
    chart.type = "col"
    chart.title = "OOH Load by Hour"
    chart.y_axis.title = "Count"
    chart.x_axis.title = "Hour"

    data_cols = {"# Vehicles": "C", "# Devices (Total)": "D", "# Monitoring Systems": "H"}
    for label, col in data_cols.items():
        values = Reference(ws, min_col=ord(col) - 64, min_row=1, max_row=last_row-1)  # include header
        series = Series(values, title=label)
        chart.append(series)

    cats = Reference(ws, min_col=1, min_row=2, max_row=last_row-1)
    chart.set_categories(cats)
    chart.height = 12
    chart.width = 28
    ws.add_chart(chart, "K2")

    wb.save(out_path)
    return out_path


def main():
    parser = argparse.ArgumentParser(description="Generate OOH Excel with fixed fleets and hourly data.")
    parser.add_argument("--date", type=str, default=None,
                        help="Report date YYYY-MM-DD (kept for compatibility, not used for logic).")
    parser.add_argument("--out", type=str, default="Out_of_Hours_Report.xlsx", help="Output Excel path.")
    args = parser.parse_args()

    if args.date:
        report_date = dt.datetime.strptime(args.date, "%Y-%m-%d").date()
    else:
        report_date = dt.date.today()

    summary_df, operator_df = build_report(report_date)
    out_path = format_and_save(summary_df, operator_df, args.out)
    print(f"Report written to {out_path}")


if __name__ == "__main__":
    main()
