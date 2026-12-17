# -*- coding: utf-8 -*-
"""
VDOT Speed Limits for MicroStation
==================================

Pulls posted speed-limit zones from VDOT's public ArcGIS REST service and plots
them into the active MicroStation model:

  * Zone centerlines (sign colours or a colour ramp by speed)
  * START signs  - MUTCD R2-1 "SPEED LIMIT nn" (black legend on white)
  * END signs    - "END / SPEED LIMIT nn" (black legend on white, black END band)
  * Functional classification (FHWA classes 1-7 + ramps), colour-coded by class
  * Traffic volume (AADT) colour-coded by volume class, with ADT labels, a legend and a
    Route / From MP / To MP / ADT milepost table (in the tool and optionally in the drawing)
  * Mileposts tab (VDOT Milepost Labeler) - .0 / .5 LRS milepost panels, leaders and
    road lines for one county + exact LRS route, with replace-previous support
    (needs Shapely 2.1.2 in Bentley Python; the tab shows the pip command if missing)

Search by the current view or by county / city (with a route drop-down listing the
routes in that jurisdiction).

Each sign is placed as a named cell (VDOT_SPD_START / VDOT_SPD_END) on its own
level so it can be filtered, turned off or re-symbolised.

Every plotted element carries an Item Type from the "VDOT_GIS_Data" library
(VDOT_SpeedLimit / VDOT_FunctionalClass / VDOT_TrafficVolume) holding the source
attributes (route, speed, class, ADT, mileposts, OBJECTID, source URL, plot time),
so they appear in Properties, Item Type reports and Explorer.

Requirements
------------
  * MicroStation CONNECT / 2023+ with Python (MSPy) and PyQt5
  * The active model must have a Geographic Coordinate System
    (e.g. VA83-SF / VA83-NF). The tool can assign one for you.

Usage
-----
  Utilities > Python > Python Manager > Load / Run  ->  VDOT_SpeedLimits_FC_Volume_Mileposts.py
  or key-in:  python load "C:\\path\\to\\VDOT_SpeedLimits_FC_Volume_Mileposts.py"

Data source
-----------
  https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services/
  VDOT_Posted_Speed_Limits/FeatureServer/0   (updated weekly by VDOT)
  Functional_Classification_on_LRS_23_Feature_Service/FeatureServer/0-2
  VDOT_Bidirectional_Traffic_Volume_2025/FeatureServer/0   (also 2024 / current)
  VA_Jurisdictions/FeatureServer/0           (county codes / extents)
  LRS_Route_Master/FeatureServer/0           (calibrated LRS routes for mileposts)
"""

import collections
import json
import math
import ssl
import sys
import time
import urllib.parse
import urllib.request

from MSPyBentley import *
from MSPyBentleyGeom import *
from MSPyECObjects import *
from MSPyDgnPlatform import *
from MSPyDgnView import *
from MSPyMstnPlatform import *

AUTHOR = "Robert Ratliff"
BUILD_DATE = "2026-11-13"
# Official VDOT logo (PNG, 154x42) embedded so the script stays a single file
VDOT_LOGO_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAAJoAAAAqCAYAAABLNUJiAAAACXBIWXMAAAsTAAALEwEAmpwYAAAAAXNSR0IArs4c6QAAAARnQU1B"
    "AACxjwv8YQUAAA3oSURBVHgB7VwJmBTFFX5VPccue6KiUcgXMF+iAcHIaTziBVGMEsTdFT9YAUUiGPgUWGDxWDfIERBEo4gccsun"
    "KyuayHrLR8SDQ9AvGiNiIKIYjj0HZna6u15ez+zMTl+7PceC8M0Pu91d9erVq6rXVa/eq14GDnGgtO+ZWUE5W7v3eHlw2wc5h6/Z"
    "vFmBNNJwANYaQXVJz5tcLtefGGA/hpALSGUYC1LWPhXVp30ZsLxj+c7jkEYaLcBW0XBO/zxfTd1ixthQaAECcVvALw8/+8ndeyCN"
    "NGxgqWj+yX27yBK+yxnrDE6AWKcElf75j+/aAWmkYQGTovmm9zsHhbqZAb8Q4sO+A6Kux4Vz/91glfmTUS92OHos+JKK0CGaGFqG"
    "ARmqpepLI16BJNFu6Przgqr6ugBwh7hroBZ6ANcHXiyeQfm9G1V1LYvkWQGhRYOCeCsk9lEEPMwRPuFC2Zrrr99dXTWhHpyi8EWP"
    "xIPXCQHD6akzVZfPATikCCrAMUT8zs346zk+XFddNTwkm1S07kZKn8/D7UhdhZZg4ELxfOCl4hnak8uYTYIsTkDJNHTuyLKfo2uh"
    "VeYPK4oOu4vWbBPAJhuHmSFbCLc88yG8PPYQJIGAqo6jDuweTQjXowbUxtXajQAlUwV2gS7fqFTG51ia6H2YsWBQICQX1GSfUcML"
    "1iz3CvaEv3L4AWgFHIPPkJKNwvCLRn0e4mWuNyJPK8pvkjNUjvWSEQfVZIl7ofDpS6HiXp8KwkMZF4omWgEJAluRK5ROjeMsOqno"
    "lJpmswGUPxgSBGf85pppPa+1y5excTZjuC8kXORHk4vxzsCyx0ESyPv9ovYCcIIukWmDisugcvR+y0LxDp49WXvtBfJz/JoXrH4Q"
    "Bq/It6N1Fa66gpTqToSwkkXlQDDPs1aDaT8XW9JQ33aTIPdRE1+nsKqPGa52+TGaHFU0LCvjDHEc8T1Gj4fpxw9xgnTYKwGfZEtQ"
    "MbrahbwcLARjErs/c8jSTpAgGtrlllKv5ujZ4ndCsGgnK/E6Y/QDbKUK+hTGaFLjM8DlWgHFq7PACgh/sC7b9KNNby0peEvp2CSn"
    "QREEsv7aVUIWthrslLUlpWqJzoHyR5fOukOVeTzf+xjn0j2+oN/Xzp2RQQL2Ik28j6O4gTrR0XtAy+6NNSU9R7af98lKq3y5YthK"
    "qWhNsYrsWoOsuY3gmUK3EyBOeG5bfZEsqJxBQsbFDKwY0byUMQlDr5lhOSSFXIcMtoZpWEy3RV5J6gUmgKvMRfl5ZF50I6JujPGu"
    "ZGC6mhoeUzEbDAG2hO6GmYRlrh7RkWERcjhCKQ9FHvT1RuSge5WuUpOFRYZY+F5rA7KQ3NoLi6IIgV8T20a6PQ/6P5unQsM2EFlj"
    "QWLNvCJlI/Joz+Equ9MSNdYkv8D1RLhFs3dC5TR63nRtbn/o2cvZ5zLommoPHD/Q68s+Mp24TieJXeAI+K1f1HfrYLMxcBWuGaAg"
    "eyNm8WiSj5oRlHvBxlG7IQ7wgrXLteWoufqQ8hzGwPHO8Pc/Rn18roI1VyqMOslYXuA4saH4GYgHhQsyJbXDAJXDDBK8hxWJJGCk"
    "umH4Kn25tR/Q799E5AwpB8B+rBjeGVKBgtWPU4vui+1ZGnZ/u+Py+cc2jfrBOZ81V1O73tOlhWfMMbBh+FKIE61uPNhfqxpzZm8v"
    "IwNybNPy4QDspxmQM9EuV6kofosqXmZMp1WDM5drNsRhRbiGrrlMMHaHvnpqmMJKYpVMX5Hhmsj2q2KiX60sfpWshT5cxSUm3gTB"
    "YRYMfNKrrxt5lC66xDGH/eoQJpsOOWa44rHMWuCb2BbCcRfnztm2jGSucEpPnVdSPb1fD7tsIUszSO6DxnQyI25wDVl5JTgBap4R"
    "mEM3zTOtNpshfqyK7ErbckYjPOHtF6GiKCiEMpVm0K+MtpW2ZHly2t8EJxQGpU1GvVKo/nG9y/szfHdR3d85oSWTLsutikdsCV65"
    "/Vta5ldYZSnc9RQMWp4DrcB72/PX0W5Pr5RMM3phIrw6uAGcIDQQSc4oG0fVcuCzo4obAd0rQgwC23rbAAkY6rZIoYxxKdpF5V/4"
    "UECZU3pStoG1Uy65zi6fvDqPkZm2w2Jb351neIdBKwiiKDMWlRDfUDYUfwBOEWKgJN2lqgpbaAWUjT43mqF/C1eXuSzrjQqfzJTa"
    "ClKlLEnObnFbJ4HMdi/Q5VOH5Bmcu2ci2jT3+WE1nCsPm9K1vaHAB6Fw2Rl2jKWCVQOJ7RWxaVRJQELV3r0Sw1/fcRIkjSz1f7SS"
    "V8cKE66K5UJ+52wTfYwfMaWwc/yeZMStaGeXb/aRZfRnp/RUQb/6qb3vtctXXxhRRX3zji4xNAisI6BntGUh2vEJJj1uTKYFcElw"
    "w8jPwQ4h9wboBzlVg33+XvI7soCpSmCZWcLrNdFbe+VSgCY3Q4S/cTk/SUgo3EW70Erahf7NKT0F58u+vPMCW5uLYmLTqD9qTbtB"
    "xv+SMWTZz0wFsEMhkVwQ7cywO0MWwj8PWkNbdXr5I2hTh70qt5WdFuGdypcpSR4Jx1VRsEnUoY3mDPNIkq121nln5T1kx0vecMcO"
    "FGKxqWOIlcw9euUpfDaP/G0PR+kiTk+EBVB5d6txRp0NlUoUVmRQp2QbncH0v/GYLPyWcvxIljXHSELehBUtb97He2iqMjs5bQII"
    "nMP4o1P7dAM7eKW5pCx6d4cW+GW80F24sm+UD2ZPIrvn51Ga8MD+VwSDM8EpDG6IpHedBK/acK4WNdBHCEIzbTX491j789pyRksV"
    "Ypf4JORN6qRIXVCZST7c1meRMDI8ALNb2hgwIRYZk7U2KkJaqh2tOevOjTnkehyjIyBuLiYWwqt3OXNnNJXRVZCCXafiyrwarE7D"
    "qPg+bC63jrK2yYzGMKV8U7RpSUrROs7feYTioXOd0tNkd33t5F9fZZcvpIzZHNB0eJJcBN1B8Q+srm8YT4p6TnNGqA++VBpqF4ET"
    "oMosXCmQ9K6TXgJViBKrLAonbjLXFysTpBjoKClRVoki6bNvueheSb23rUWiqMDMI7ndy98rs4mZVhSpQmVm94QWvpWkJ8g5WxLb"
    "eG2VlkDcA1UTGsEJtF1nqm0jshnJDKsivqYzfFTV9+p/um6wLBdZvlMtj8ksgMRnJNPMnziSVjQ2d2uDAuyBloliK2Tn923sM8aW"
    "tnL4FiJ/LXQfYx/Qpl3bfebrBkbgO0rXvf+AuIXWP5LPLv5u1Hx8RatGALTbTAybT6LEvggAi2Bnb1lXzsJzj4CpU7WIafIj22g4"
    "PI3RMvLnfPR2/dS+GzlzdmiSunUmjjl3JVty0NJI9gDeF2TsMuqr9roMQ4ySHKSlUF6enFsdNRsPurhvXd0vdABc+yU364bb7aYV"
    "V3C/xNsJWfklTaM96W25GBF/QfXnR3gYDylSvHW3qMeFxuoY44GoERUtx9zuW5/rZzUcWooSvXfH5MhgMvwaBcqMhU0L/cukHJca"
    "nc36dkjSTkuJooXApVJE9Uam6UlrYCzfl9/pCcSDY5jZaoLGiuKvoWDtYrotNU3fzQO5HiuLt0Mi0J2c0GKrfAptB6aERo6poS1y"
    "BH6KLYXotStnzeWter5J2bQDlygCN8Obdx8zknBke1WGV+lDVayTzDwfWcknxyixrMkWpeFmETLsFihWQ0ZOHSQDqyU5DqTs+4Tc"
    "2R9+SW95mS2BQZ0Yh+K6qZf0siPPz86ayzjbqy8UuTBfBgamQLzQNgMxfIx8rYLilulW+dFbsdMrGi+39+nhW6byYCEPWshmpLEq"
    "Z+UnRNyl2b+QEiSmMin9EIZxZTkp217rTFOC18VdZXbujtqVt9SikGfqogWRKICKi/xOnLOtIcYGjD5b0YTEtcjTz7b7uaI+gCz4"
    "u4DdNwoEVcnUFO2baHlmkMNYn52MdleDbHRpQFV9FJLFyYoMWCFn9q7DZFc/FUeRAXWlvQpscytGrKSownZoPq9Png522KtK8dSh"
    "B0Kznynsp8Xov8iw2j2jwW4XeIiiAVVciImgir7i5RGztO8iWqx/45CjoAYLic+bGocmfhgjmb4+K5laumJ4e9HUvAMolNGwcWTL"
    "XgE7iCZe4e8YmtqemEmcpJ6ageP75TZkiU20u7zcEb0Qe49kHrmoS/m+gFV+5pC1ncgQb44EyPwgbBz6FSSC25eeA0pWIp8SQkaQ"
    "PC8Sk2VJDoCER6HOd8ixW8UOw9bmQoB3zpRFjt/LU2Ivu9QgbdCFT5bEvlaVviVoX3K5vReb0o/XfgavjauBOJFyRdNQXdL7co/E"
    "33dKT87O+/Pm7lgIaZy2aJOPlc+Yt2OrCrjOKb3E+GO1k/sUQRqnLdrsq3hF5rNoUT/oiJiB5JLYgqNTel4KaZyWaDNFO3P+x1+Q"
    "22e+4wIMOnq4623ftD6TMPYbwTROC7TpgGLZZWf7AspH5JTtElc5hH8hiC0gSXtARQpQyp7cjEGzWLJRgDROGtp85qgv6TWaS1Lc"
    "H5zGQhXyjLy5ux6GNE5ZtO1fLiLkztu5TEWsggRBs9s3uZk1syCNUxptrmgaKGhdBolBobVyArPxsaVx6uCEKFrWnO3bSWGmkZEf"
    "z+EVVRVKSe6cbZsgjVMeJ0TRNORUqws41z4qYa3PTqSQAtUpeXM/WWh1uiONUw8n3I1QXdr3Shfy6RzV641/CosejlGs9F0K8UzP"
    "mbXjn5DGaYOT5q86Wtqvq4fDr2i+cmt/TUegUi8z+bMzH/30+/QslkYaaSSE/wONGJcIYchYxgAAAABJRU5ErkJggg==")

from PyQt5 import QtCore, QtGui, QtWidgets
from PyQt5.QtCore import Qt

# Milepost engine dependencies (Shapely lives in Bentley Python's user site-packages).
import re
import site
import threading
from dataclasses import dataclass, field
from datetime import datetime, timezone
from decimal import Decimal, ROUND_CEILING, ROUND_FLOOR
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

try:
    site.addsitedir(site.getusersitepackages())
    from shapely.geometry import LineString, MultiPolygon, Point, Polygon
    from shapely.validation import explain_validity
    SHAPELY_ERROR = None
except Exception as _exc:  # noqa: BLE001 - Mileposts tab explains how to install it
    SHAPELY_ERROR = str(_exc) or _exc.__class__.__name__
SHAPELY_PIP = ("& 'C:\\ProgramData\\Bentley\\PowerPlatformPython\\python\\python.exe' -m pip install "
               "--user --only-binary=:all: --no-deps shapely==2.1.2")


# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
SERVICE_URL = ("https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services/"
               "VDOT_Posted_Speed_Limits/FeatureServer/0")
OUT_FIELDS = ["OBJECTID", "CAR_SPEED_LIMIT", "TRUCK_SPEED_LIMIT", "ROUTE_COMMON_NAME",
              "RTE_TYPE_CD", "RTE_TYPE_NM", "START_LABEL", "END_LABEL", "LENGTH",
              "LOC_COMP_DIRECTIONALITY_NAME", "SPEEDZONE_TYPE_DSC", "AUTHORITY_DSC",
              "FROM_JURISDICTION", "FROM_DISTRICT"]
PAGE_SIZE = 2000
MAX_LINESTRING_PTS = 4000
LARGE_RESULT_WARNING = 15000

REST_ROOT = "https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services/"
JURIS_URL = REST_ROOT + "VA_Jurisdictions/FeatureServer/0"
FC_URL = REST_ROOT + "Functional_Classification_on_LRS_23_Feature_Service/FeatureServer"
# (layer id, chip label, out fields, on by default)
FC_LAYERS = [(0, "Prime", ["OBJECTID", "RTE_NM", "JURIS_NO", "STATE_FUNCT_CLASS_ID", "FUNCT_CLASS_DESC"], True),
             (1, "Non-prime", ["OBJECTID", "RTE_NM", "JURIS_NO", "STATE_FUNCT_CLASS_ID", "FUNCT_CLASS_DESC"], True),
             (2, "Ramps", ["OBJECTID", "RTE_NM", "TMPD_FUNCTIONAL_CLASS_DSC"], False)]

# Functional class id -> (name, RGB, weight, line style). Ramps are dashed, lighter versions of their mainline.
FC_CLASSES = {
    1: ("Interstate", (230, 57, 70), 7, 0),
    2: ("Other Freeway / Expressway", (247, 127, 0), 6, 0),
    3: ("Other Principal Arterial", (255, 196, 0), 5, 0),
    4: ("Minor Arterial", (176, 82, 201), 4, 0),
    5: ("Major Collector", (52, 140, 235), 3, 0),
    6: ("Minor Collector", (46, 184, 114), 2, 0),
    7: ("Local", (150, 160, 170), 1, 0),
    11: ("Interstate Ramp", (241, 140, 148), 3, 2),
    12: ("Freeway / Expressway Ramp", (250, 179, 112), 3, 2),
    13: ("Principal Arterial Ramp", (255, 222, 122), 2, 2),
    14: ("Minor Arterial Ramp", (210, 160, 225), 2, 2),
    15: ("Collector / Local Ramp", (150, 190, 235), 1, 2),
    19: ("Ramp (unclassified)", (200, 200, 200), 1, 2),
}
FC_NAME_TO_ID = {"interstate": 1, "other freeways and expressways": 2, "other principal arterial": 3,
                 "other pricipal arterial": 3, "minor arterial": 4, "major collector": 5,
                 "minor collector": 6, "local": 7}

# Traffic volume (AADT) services: (label, layer url)
VOL_SOURCES = [("2025", REST_ROOT + "VDOT_Bidirectional_Traffic_Volume_2025/FeatureServer/0"),
               ("2024", REST_ROOT + "VDOT_Traffic_Volume_2024/FeatureServer/0"),
               ("Current", REST_ROOT + "VDOT_Bidirectional_Traffic_Volume/FeatureServer/0")]
VOL_URL = VOL_SOURCES[0][1]
VOL_FIELDS = ["OBJECTID", "ROUTE_COMMON_NAME", "RTE_TYPE_CD", "START_LABEL", "END_LABEL", "ADT", "ADT_QUALITY",
              "AAWDT", "K_FACTOR", "DIRECTION_FACTOR", "PERCENT_TRUCK_2_AXLE", "PERCENT_TRUCK_3_AXLE",
              "PERCENT_TRUCK_1_TRAIL", "PERCENT_TRUCK_2_TRAIL", "PERCENT_BUS", "ROUTE_FROM_MEASURE",
              "ROUTE_TO_MEASURE", "FROM_JURISDICTION", "LOC_COMP_DIRECTIONALITY_NAME", "DATA_DATE"]
# ADT class: (upper bound, label, RGB, line weight). Last class has no upper bound.
VOL_CLASSES = [
    (1000, "< 1,000", (46, 184, 114), 1),
    (5000, "1,000 – 5,000", (163, 217, 119), 2),
    (10000, "5,000 – 10,000", (241, 196, 15), 3),
    (20000, "10,000 – 20,000", (247, 127, 0), 4),
    (40000, "20,000 – 40,000", (230, 57, 70), 5),
    (80000, "40,000 – 80,000", (190, 40, 130), 6),
    (None, "80,000 +", (110, 60, 200), 7),
]
VOL_NO_DATA = ("No count", (150, 160, 170), 1)

# Item Types attached to every plotted element (library, then item type -> [(property, python type)])
ITEM_LIBRARY = "VDOT_GIS_Data"
ITEM_SCHEMAS = {
    "VDOT_SpeedLimit": [
        ("Feature", str), ("Route", str), ("Direction", str), ("CarSpeedLimit_MPH", int),
        ("TruckSpeedLimit_MPH", int), ("RouteType", str), ("SpeedZoneType", str), ("Authority", str),
        ("FromLocation", str), ("ToLocation", str), ("Jurisdiction", str), ("District", str),
        ("SourceObjectId", int), ("Source", str), ("PlottedUTC", str)],
    "VDOT_FunctionalClass": [
        ("Feature", str), ("Route", str), ("RouteId", str), ("FunctionalClassId", int),
        ("FunctionalClass", str), ("SourceDescription", str), ("JurisdictionNo", int),
        ("SourceObjectId", int), ("Source", str), ("PlottedUTC", str)],
    "VDOT_TrafficVolume": [
        ("Feature", str), ("Route", str), ("Direction", str), ("ADT", int), ("AAWDT", int),
        ("ADTQuality", str), ("VolumeClass", str), ("TruckPercent", float), ("FromMP", float),
        ("ToMP", float), ("Miles", float), ("FromLocation", str), ("ToLocation", str),
        ("Jurisdiction", str), ("DataYear", str), ("DataDate", str), ("SourceObjectId", int),
        ("Source", str), ("PlottedUTC", str)],
}

ROUTE_TYPES = [("IS", "Interstate"), ("US", "US Route"), ("SR", "State Route"),
               ("SC", "Secondary"), ("FR", "Frontage"), ("ST", "Street")]
# Speed-service route prefix -> functional-class RTE_NM type code
FC_ROUTE_CODES = {"I": "IS", "US": "US", "VA": "SR", "SC": "SC", "FR": "FR"}

# Colour ramp used when "Colour lines by speed" is selected (RGB)
SPEED_RAMP = [(15, (46, 204, 113)), (25, (39, 174, 96)), (35, (163, 217, 119)),
              (45, (241, 196, 15)), (55, (243, 156, 18)), (65, (231, 76, 60)),
              (999, (155, 89, 182))]

SIGN_ASPECT = 1.25  # R2-1 is 24" x 30"

# UI palettes (light / dark mode)
THEMES = {
    "dark": dict(bg="#16181d", card="#1f2229", cardhi="#272b34", border="#2f3440", text="#e8eaef",
                 muted="#8b93a5", accent="#4f8cff", ok="#2ecc71", warn="#f5a524", err="#ff5d5d",
                 alt="#22262e", knob_off="#3a3f4b", scroll="#3a3f4b", prim_hover="#6a9dff",
                 prim_dis="#2c3d63", prim_dis_text="#9fb3d9", sel="rgba(79,140,255,0.35)",
                 chip_on="rgba(79,140,255,0.18)", seg_on="rgba(79,140,255,0.22)"),
    "light": dict(bg="#f3f5f9", card="#ffffff", cardhi="#f0f3f8", border="#d8dde7", text="#1b1f27",
                  muted="#5f6878", accent="#2f6fec", ok="#1e9e57", warn="#c27c0e", err="#d93c3c",
                  alt="#f7f9fc", knob_off="#c3cad6", scroll="#c3cad6", prim_hover="#4a84f5",
                  prim_dis="#b9cdf5", prim_dis_text="#f4f7ff", sel="rgba(47,111,236,0.20)",
                  chip_on="rgba(47,111,236,0.12)", seg_on="rgba(47,111,236,0.14)"),
}
THEME = dict(THEMES["dark"], name="dark")
C_BG = C_CARD = C_CARD_HI = C_BORDER = C_TEXT = C_MUTED = C_ACCENT = C_OK = C_WARN = C_ERR = ""


def set_palette(name):
    """Switch the module colour constants to a theme ('dark' or 'light')."""
    global C_BG, C_CARD, C_CARD_HI, C_BORDER, C_TEXT, C_MUTED, C_ACCENT, C_OK, C_WARN, C_ERR
    t = THEMES.get(name) or THEMES["dark"]
    THEME.clear()
    THEME.update(t, name=name if name in THEMES else "dark")
    C_BG, C_CARD, C_CARD_HI, C_BORDER, C_TEXT = t["bg"], t["card"], t["cardhi"], t["border"], t["text"]
    C_MUTED, C_ACCENT, C_OK, C_WARN, C_ERR = t["muted"], t["accent"], t["ok"], t["warn"], t["err"]
    return t


set_palette("dark")


def sel_color():
    c = QtGui.QColor(C_ACCENT)
    c.setAlpha(110 if THEME["name"] == "dark" else 55)
    return c


def speed_rgb(speed):
    for limit, rgb in SPEED_RAMP:
        if (speed or 0) <= limit:
            return rgb
    return SPEED_RAMP[-1][1]


def vol_class(adt):
    """Index into VOL_CLASSES for an ADT value, or -1 when there is no count."""
    if not adt or adt <= 0:
        return -1
    for i, (hi, _l, _c, _w) in enumerate(VOL_CLASSES):
        if hi is None or adt < hi:
            return i
    return len(VOL_CLASSES) - 1


def vol_info(ci):
    """(label, RGB, weight) for a volume class index."""
    return VOL_NO_DATA if ci < 0 else VOL_CLASSES[ci][1:]


def vol_truck_pct(a):
    vals = [a.get(k) for k in ("PERCENT_TRUCK_2_AXLE", "PERCENT_TRUCK_3_AXLE",
                               "PERCENT_TRUCK_1_TRAIL", "PERCENT_TRUCK_2_TRAIL")]
    vals = [v for v in vals if v is not None]
    return sum(vals) if vals else None


def vol_route(a):
    """Route name without the '(Russell County)' suffix used on secondary routes."""
    import re
    return re.sub(r"\s*\([^)]*\)\s*$", "", a.get("ROUTE_COMMON_NAME") or "").strip()


def vol_miles(feature):
    a = feature.get("attributes") or {}
    fm, to = a.get("ROUTE_FROM_MEASURE"), a.get("ROUTE_TO_MEASURE")
    if fm is not None and to is not None and to > fm:
        return to - fm
    return feature_miles(feature)


def vol_where(jurisdiction, route_names, route_text, main_direction_only):
    clauses = []
    if jurisdiction:
        j = sql_str(jurisdiction)
        clauses.append("(FROM_JURISDICTION = %s OR TO_JURISDICTION = %s)" % (j, j))
    rc = route_clause(route_text, route_names)
    if rc:
        clauses.append(rc)
    if main_direction_only:
        # Divided roads carry the same two-way ADT on both carriageways; keep ramps from either side
        clauses.append("(LOC_COMP_DIRECTIONALITY_NAME IS NULL OR LOC_COMP_DIRECTIONALITY_NAME <> 'Master Non-Prime'"
                       " OR ROUTE_COMMON_NAME LIKE '%Ramp%')")
    return " AND ".join(clauses) or "1=1"


def feature_miles(feature):
    """Zone length in miles from its WGS84 geometry (the LENGTH field is the whole route's length)."""
    total = 0.0
    for path in (feature.get("geometry") or {}).get("paths", []):
        for (x1, y1), (x2, y2) in zip(path, path[1:]):
            p1, p2 = math.radians(y1), math.radians(y2)
            a = (math.sin((p2 - p1) / 2) ** 2 +
                 math.cos(p1) * math.cos(p2) * math.sin(math.radians(x2 - x1) / 2) ** 2)
            total += 7917.6 * math.asin(min(1.0, math.sqrt(a)))
    return total


def fc_class_id(attrs):
    """Functional class id for a Prime / Non-prime / Ramp feature (ramps map to 11-15, 19)."""
    if "TMPD_FUNCTIONAL_CLASS_DSC" in attrs:
        d = (attrs.get("TMPD_FUNCTIONAL_CLASS_DSC") or "").strip().lower()
        base = int(d[0]) if d[:1].isdigit() else FC_NAME_TO_ID.get(d.split("\n")[0].strip())
        if not base:
            return 19
        return 10 + base if base <= 4 else 15
    try:
        cid = int(attrs.get("STATE_FUNCT_CLASS_ID"))
        if cid in FC_CLASSES:
            return cid
    except (TypeError, ValueError):
        pass
    return FC_NAME_TO_ID.get((attrs.get("FUNCT_CLASS_DESC") or "").strip().lower(), 7)


def fc_route_label(attrs):
    """'R-VA   US00019NB' -> 'US 19', 'R-VA083SC00615EB' -> 'SC 615', 'S-VA060NP PRICES FORK RD' -> 'Prices Fork Rd'."""
    import re
    nm = (attrs.get("RTE_NM") or "").strip()
    m = re.match(r"R-VA[\d ]*(IS|US|SR|SC|FR)0*(\d+)", nm)
    if m:
        return {"IS": "I-", "US": "US ", "SR": "VA ", "SC": "SC ", "FR": "FR "}[m.group(1)] + m.group(2)
    m = re.match(r"S-VA\d*\w\w (.+)", nm)
    if m:
        return m.group(1).strip().title()
    return ""


_ROUTE_RE = None


def _route_parts(name):
    """'BUS US-11N (2 City of Lexington)' -> ('BUS ', 'US', '11', 'N', ' (2 City of Lexington)') or None."""
    import re
    global _ROUTE_RE
    if _ROUTE_RE is None:
        _ROUTE_RE = re.compile(r"^((?:[A-Z]{2,4} )?)(I|US|VA|SC|FR)-(\d+)([NSEW]?)(.*)$")
    m = _ROUTE_RE.match(name or "")
    return m.groups() if m else None


TYPE_ORDER = {"I": 0, "US": 1, "VA": 2, "SC": 3, "FR": 4}


def group_routes(names):
    """Collapse direction variants into one entry: [(label, [exact names...]), ...] sorted I, US, VA, SC, FR, streets."""
    groups = {}
    for n in names:
        p = _route_parts(n)
        if p:
            prefix, typ, num, _dir, rest = p
            label = "%s%s-%s%s" % (prefix, typ, num, rest)
            key = (0, TYPE_ORDER[typ], int(num), prefix, rest)
        else:
            label = n
            key = (1, 0, 0, "", n.lower())
        g = groups.setdefault(label, [key, []])
        g[1].append(n)
    return [(label, sorted(v[1])) for label, v in sorted(groups.items(), key=lambda kv: kv[1][0])]


def juris_key(name):
    """Normalise 'City of Salem' / 'Salem city' / 'Town of Vienna' / 'Vienna town' to a common key."""
    n = " ".join((name or "").lower().split())
    for kind in ("city", "town"):
        if n.startswith(kind + " of "):
            return n[len(kind) + 4:] + " " + kind
    return n


def juris_sort_key(name):
    n = name.lower()
    group = 1 if n.startswith("city of") else 2 if n.startswith("town of") else 0 if "county" in n else 3
    return group, juris_key(name)


def sql_str(s):
    return "'%s'" % s.replace("'", "''")


def fc_route_where(route_names):
    """FC RTE_NM clause for speed-service route names, or None when the route can't be mapped."""
    likes = set()
    for n in route_names:
        p = _route_parts(n)
        if not p:
            return None
        likes.add("RTE_NM LIKE '%%%s%05d%%'" % (FC_ROUTE_CODES[p[1]], int(p[2])))
    return "(%s)" % " OR ".join(sorted(likes)) if likes else None


# --------------------------------------------------------------------------- #
# REST access (runs on a worker thread)
# --------------------------------------------------------------------------- #
def _urllib_post(url, data, timeout):
    req = urllib.request.Request(url, data=data, headers={
        "User-Agent": "MicroStation-VDOT-SpeedLimits/1.0",
        "Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, timeout=timeout, context=ssl.create_default_context()) as resp:
        return resp.read().decode("utf-8")


def _curl_post(url, data, timeout):
    # Windows' curl.exe handles IPv6/IPv4 fallback and the system cert store,
    # which rescues networks where some ArcGIS Online edge IPs are unreachable.
    import subprocess
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    out = subprocess.run(["curl.exe", "-s", "-S", "--fail", "-m", str(timeout * 3), "--connect-timeout",
                          str(timeout), "-X", "POST", "--data-binary", "@-", url],
                         input=data, capture_output=True, timeout=timeout * 4, creationflags=flags)
    if out.returncode != 0:
        raise RuntimeError(out.stderr.decode("utf-8", "replace").strip() or "curl exit %d" % out.returncode)
    return out.stdout.decode("utf-8")


def _http_json(url, params, retries=3, timeout=45):
    data = urllib.parse.urlencode(params).encode("utf-8")
    last_err = None
    for attempt in range(retries):
        for transport in (_urllib_post, _curl_post):
            try:
                payload = json.loads(transport(url, data, timeout))
            except Exception as e:  # noqa: BLE001 - try the next transport / attempt
                last_err = e
                continue
            if "error" in payload:
                raise RuntimeError(payload["error"].get("message", "Service error"))
            return payload
        time.sleep(1.5 * (attempt + 1))
    raise RuntimeError("Could not reach VDOT service: %s" % last_err)


ROUTE_PREFIX_ALIASES = {"IS": "I", "I": "I", "INTERSTATE": "I", "US": "US", "SR": "VA", "VA": "VA",
                        "SC": "SC", "FR": "FR"}


def normalize_route(text):
    """'is 81' -> 'I-81', 'SR7' -> 'VA-7', 'us-29' -> 'US-29'; other text passes through upper-cased."""
    import re
    t = " ".join(text.upper().split())
    m = re.match(r"^(INTERSTATE|IS|I|US|SR|VA|SC|FR)\s*-?\s*(\d+[A-Z]?)$", t)
    return "%s-%s" % (ROUTE_PREFIX_ALIASES[m.group(1)], m.group(2)) if m else t


def route_clause(route_text, route_names=None):
    """ROUTE_COMMON_NAME filter for an exact list of names or free text (None if neither)."""
    if route_names:
        return "ROUTE_COMMON_NAME IN (%s)" % ",".join(sql_str(n) for n in route_names)
    if not route_text:
        return None
    safe = normalize_route(route_text).replace("'", "''")
    if safe[-1:].isdigit():
        # Match the exact route number followed by a direction / space so I-81 doesn't hit I-810
        likes = ["UPPER(ROUTE_COMMON_NAME) LIKE '%%%s%s%%'" % (safe, s) for s in ("N", "S", "E", "W", " ", "R")]
        likes.append("UPPER(ROUTE_COMMON_NAME) LIKE '%%%s'" % safe)
        return "(%s)" % " OR ".join(likes)
    return "UPPER(ROUTE_COMMON_NAME) LIKE '%%%s%%'" % safe


def build_where(route_text, route_types, min_speed, max_speed, jurisdiction=None, route_names=None):
    clauses = ["CAR_SPEED_LIMIT >= %d" % min_speed, "CAR_SPEED_LIMIT <= %d" % max_speed]
    if jurisdiction:
        j = sql_str(jurisdiction)
        clauses.append("(FROM_JURISDICTION = %s OR TO_JURISDICTION = %s)" % (j, j))
    if route_types:
        clauses.append("RTE_TYPE_CD IN (%s)" % ",".join("'%s'" % t for t in route_types))
    rc = route_clause(route_text, route_names)
    if rc:
        clauses.append(rc)
    return " AND ".join(clauses)


def envelope_params(envelope):
    if not envelope:
        return {}
    xmin, ymin, xmax, ymax = envelope
    return {
        "geometry": json.dumps({"xmin": xmin, "ymin": ymin, "xmax": xmax, "ymax": ymax,
                                "spatialReference": {"wkid": 4326}}),
        "geometryType": "esriGeometryEnvelope",
        "inSR": 4326,
        "spatialRel": "esriSpatialRelIntersects",
    }


def query_extent(url, where):
    """WGS84 (xmin, ymin, xmax, ymax) of the features matching where, or None."""
    ext = _http_json(url + "/query", {"where": where, "returnExtentOnly": "true", "outSR": 4326,
                                      "f": "json"}).get("extent") or {}
    if ext.get("xmin") is None or ext.get("xmin") == "NaN":
        return None
    return ext["xmin"], ext["ymin"], ext["xmax"], ext["ymax"]


def distinct_values(url, field, where="1=1"):
    vals, offset = [], 0
    while True:
        page = _http_json(url + "/query", {"where": where, "outFields": field, "returnDistinctValues": "true",
                                           "returnGeometry": "false", "orderByFields": field,
                                           "resultOffset": offset, "resultRecordCount": PAGE_SIZE, "f": "json"})
        batch = [f["attributes"].get(field) for f in page.get("features", [])]
        vals.extend(v for v in batch if v not in (None, ""))
        offset += len(batch)
        if not batch or not page.get("exceededTransferLimit", False):
            return vals


class FetchWorker(QtCore.QThread):
    """Downloads features for one or more query jobs.

    jobs is a list of dicts {url, where, envelope, fields, tag, label} or a callable returning one
    (called on the worker thread so slow look-ups such as county extents don't block the UI).
    """
    progress = QtCore.pyqtSignal(int, int)
    message = QtCore.pyqtSignal(str)
    done = QtCore.pyqtSignal(list)
    failed = QtCore.pyqtSignal(str)

    def __init__(self, jobs, parent=None):
        super().__init__(parent)
        self.jobs = jobs
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        try:
            jobs = self.jobs() if callable(self.jobs) else self.jobs
            counts = []
            for j in jobs:
                self.message.emit("Counting %s…" % j["label"])
                p = {"where": j["where"], "f": "json", "returnCountOnly": "true"}
                p.update(envelope_params(j.get("envelope")))
                counts.append(int(_http_json(j["url"] + "/query", p).get("count", 0)))
            total = sum(counts)
            self.progress.emit(0, max(total, 1))
            features, got = [], 0
            for j, count in zip(jobs, counts):
                offset = 0
                while count and not self._cancel:
                    self.message.emit("Downloading %s – %d of %d…" % (j["label"], min(got + PAGE_SIZE, total), total))
                    p = {"where": j["where"], "f": "json", "outFields": ",".join(j["fields"]),
                         "returnGeometry": "true", "outSR": 4326, "orderByFields": "OBJECTID",
                         "resultOffset": offset, "resultRecordCount": PAGE_SIZE}
                    p.update(envelope_params(j.get("envelope")))
                    page = _http_json(j["url"] + "/query", p)
                    batch = page.get("features", [])
                    for f in batch:
                        f["_tag"] = j.get("tag")
                    features.extend(batch)
                    offset += len(batch)
                    got += len(batch)
                    self.progress.emit(min(got, total), total)
                    if not batch or not page.get("exceededTransferLimit", False):
                        break
            if self._cancel:
                self.failed.emit("Download cancelled.")
            else:
                self.done.emit(features)
        except Exception as e:  # noqa: BLE001
            self.failed.emit(str(e))


class LookupWorker(QtCore.QThread):
    """Runs fn() on a worker thread and emits its result (used for county / route lists)."""
    done = QtCore.pyqtSignal(object)
    failed = QtCore.pyqtSignal(str)

    def __init__(self, fn, parent=None):
        super().__init__(parent)
        self.fn = fn

    def run(self):
        try:
            self.done.emit(self.fn())
        except Exception as e:  # noqa: BLE001
            self.failed.emit(str(e))


# --------------------------------------------------------------------------- #
# MicroStation helpers
# --------------------------------------------------------------------------- #
class Dgn:
    """Thin wrapper around the active model for geometry/symbology creation."""

    def __init__(self):
        self.model = ISessionMgr.ActiveDgnModelRef
        self.dm = self.model.GetDgnModel()
        self.file = ISessionMgr.GetActiveDgnFile()
        self.is3d = self.model.Is3d()
        self.gcs = DgnGCS.FromModel(self.model, True)
        self._colors = {}
        self._levels = {}
        self._items = {}
        self._item_libs = []
        self.tagged = 0
        self.tag_errors = []
        self.run_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.font = DgnFontManager.GetDefaultTrueTypeFont()

    # ---- item types -------------------------------------------------------
    def begin_tagging(self):
        """Reset per-plot tag counters; re-resolve item types in case the active file changed."""
        self.file = self.model.GetDgnFile()
        self._items, self._item_libs = {}, []
        self.tagged, self.tag_errors = 0, []
        self.run_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    def item_type(self, name):
        """The named Item Type in the VDOT_GIS_Data library, created / extended when missing."""
        if name in self._items:
            return self._items[name]
        ptypes = {str: CustomProperty.Type1.eString, int: CustomProperty.Type1.eInteger,
                  float: CustomProperty.Type1.eDouble}
        lib = ItemTypeLibrary.FindByName(ITEM_LIBRARY, self.file)
        dirty = lib is None
        if lib is None:
            lib = ItemTypeLibrary(ITEM_LIBRARY, self.file, False)
        item = lib.GetItemTypeByName(name)
        if item is None:
            item = lib.AddItemType(name, False)
            dirty = True
        if item is None:
            raise RuntimeError("could not create Item Type %s" % name)
        for prop, typ in ITEM_SCHEMAS[name]:
            if item.GetPropertyByName(prop) is None:
                p = item.AddProperty(prop, False)
                if p is None or not p.SetType(ptypes[typ]):
                    raise RuntimeError("could not add property %s.%s" % (name, prop))
                dirty = True
        if dirty and not lib.Write():
            raise RuntimeError("could not save Item Type library %s" % ITEM_LIBRARY)
        self._item_libs.append(lib)   # keep the library alive while its item type is in use
        self._items[name] = item
        return item

    def tag(self, eeh, item):
        """Attach (item type name, {property: value}) to an element already in the model."""
        if not item:
            return
        name, values = item
        try:
            inst = CustomItemHost(eeh, False).ApplyCustomItem(self.item_type(name))
            if inst is None:
                raise RuntimeError("ApplyCustomItem failed")
            types = dict(ITEM_SCHEMAS[name])
            values = dict(values, PlottedUTC=self.run_utc)
            for prop, v in values.items():
                typ = types.get(prop)
                if typ is None or v is None or v == "":
                    continue
                try:
                    v = typ(v)
                except (TypeError, ValueError):
                    continue
                inst.SetValue(prop, ECValue(v))
            if inst.WriteChanges() != 0:
                raise RuntimeError("WriteChanges failed")
            self.tagged += 1
        except Exception as e:  # noqa: BLE001 - metadata must never stop a plot
            if len(self.tag_errors) < 5:
                self.tag_errors.append(str(e))

    # ---- units / coordinates ---------------------------------------------
    def uor_per_master(self):
        mi = self.dm.GetModelInfo()
        per_storage = mi.GetUorPerStorage()
        try:
            status, factor = mi.GetStorageUnit().GetConversionFactorFrom(mi.GetMasterUnit())
            if status == 0 and factor > 0:
                return per_storage * factor
        except Exception:  # noqa: BLE001
            pass
        return per_storage

    def ll_to_uor(self, lon, lat):
        gp = GeoPoint()
        gp.Init(lon, lat, 0.0)
        pt = DPoint3d()
        if self.gcs.UorsFromLatLong(pt, gp) != ReprojectStatus.eREPROJECT_Success:
            return None
        pt.z = 0.0
        return pt

    def uor_to_ll(self, x, y):
        gp = GeoPoint()
        self.gcs.LatLongFromUors(gp, DPoint3d(x, y, 0.0))
        return gp.longitude, gp.latitude

    def view_corners(self):
        vs = IViewManager.GetActiveViewSet()
        vp = vs.GetSelectedViewport() if vs else None
        if vp is None:
            return None
        vi = vp.GetViewInfo()
        o, d, rot = vi.GetOrigin(), vi.GetDelta(), vi.GetRotation()
        xv, yv = DVec3d(), DVec3d()
        rot.GetRow(xv, 0)
        rot.GetRow(yv, 1)
        pts = []
        for i, j in ((0, 0), (1, 0), (1, 1), (0, 1)):
            pts.append((o.x + xv.x * d.x * i + yv.x * d.y * j,
                        o.y + xv.y * d.x * i + yv.y * d.y * j))
        return pts, d.x

    def view_envelope_ll(self):
        res = self.view_corners()
        if res is None:
            return None
        lls = [self.uor_to_ll(x, y) for x, y in res[0]]
        lons = [p[0] for p in lls]
        lats = [p[1] for p in lls]
        return min(lons), min(lats), max(lons), max(lats)

    def view_width_master(self):
        res = self.view_corners()
        return res[1] / self.uor_per_master() if res else 1000.0

    def extent_master(self, features):
        """Largest side of the features' bounding box, in master units (None if unknown)."""
        lons, lats = [], []
        for f in features:
            for path in (f.get("geometry") or {}).get("paths", []):
                for c in path:
                    lons.append(c[0])
                    lats.append(c[1])
        if not lons:
            return None
        a = self.ll_to_uor(min(lons), min(lats))
        b = self.ll_to_uor(max(lons), max(lats))
        if a is None or b is None:
            return None
        return max(abs(b.x - a.x), abs(b.y - a.y)) / self.uor_per_master()

    # ---- symbology --------------------------------------------------------
    def color(self, rgb):
        if rgb not in self._colors:
            self._colors[rgb] = DgnColorMap.CreateElementColor(IntColorDef(*rgb), None, None, self.file)
        return self._colors[rgb]

    def level(self, name):
        if name not in self._levels:
            lc = self.file.GetLevelCache()
            lh = lc.GetLevelByName(name)
            if not lh.IsValid():
                lc.CreateLevel(name, LEVEL_NULL_CODE, LEVEL_NULL_ID)
                lc.Write()
                lh = lc.GetLevelByName(name)
            self._levels[name] = lh.GetLevelId()
        return self._levels[name]

    @staticmethod
    def _symb(eeh, color, weight, level_id, style=0):
        s = ElementPropertiesSetter()
        s.SetColor(color)
        s.SetWeight(weight)
        s.SetLevel(level_id)
        if style:
            s.SetLinestyle(style, None)
        s.Apply(eeh)

    # ---- primitives -------------------------------------------------------
    def linestring(self, pts, color, weight, level_id, style=0):
        eeh = EditElementHandle()
        LineStringHandler.CreateLineStringElement(eeh, None, DPoint3dArray(pts), self.is3d, self.model)
        self._symb(eeh, color, weight, level_id, style)
        return eeh

    def shape(self, pts, color, weight, level_id, fill=None):
        eeh = EditElementHandle()
        ShapeHandler.CreateShapeElement(eeh, None, DPoint3dArray(pts), self.is3d, self.model)
        self._symb(eeh, color, weight, level_id)
        if fill is not None:
            eeh.GetHandler().AddSolidFill(eeh, fill, True)
        return eeh

    def text(self, s, x, y, h, color, level_id, bold=True, left=False, angle=0.0):
        tbp = TextBlockProperties.Create(self.dm)
        pp = ParagraphProperties.Create(self.dm)
        pp.SetJustification(TextElementJustification.eLeftMiddle if left else TextElementJustification.eCenterMiddle)
        rp = RunProperties.Create(self.font, DPoint2d(h * 0.85, h), self.dm)
        rp.SetColor(color)
        rp.SetIsBold(bold)
        tb = TextBlock(tbp, pp, rp, self.dm)
        tb.SetParagraphPropertiesForAdd(pp)
        tb.AppendText(s)
        if angle:
            tb.SetOrientation(RotMatrix.FromAxisAndRotationAngle(2, angle))
        tb.SetUserOrigin(DPoint3d(x, y, 0.0))
        eeh = EditElementHandle()
        TextElemHandler.CreateElement(eeh, None, tb)
        self._symb(eeh, color, 0, level_id)
        return eeh

    def cell(self, name, origin, children, item=None):
        rot = RotMatrix()
        rot.InitIdentity()
        c = EditElementHandle()
        NormalCellHeaderHandler.CreateCellElement(c, name, origin, rot, self.is3d, self.model)
        for ch in children:
            NormalCellHeaderHandler.AddChildElement(c, ch)
        NormalCellHeaderHandler.AddChildComplete(c)
        c.AddToModel()
        self.tag(c, item)
        return c.GetElementId()

    def add(self, eeh, item=None):
        eeh.AddToModel()
        self.tag(eeh, item)
        return eeh.GetElementId()

    def delete_ids(self, ids):
        n = 0
        for eid in ids:
            try:
                eeh = EditElementHandle(eid, self.model)
                if eeh.IsValid() and eeh.DeleteFromModel() == 0:
                    n += 1
            except Exception:  # noqa: BLE001
                pass
        return n

    def zoom_to_ids(self, ids, margin=1.12):
        """Fit the selected view to the range of the given elements."""
        xs, ys = [], []
        for eid in ids:
            try:
                eeh = EditElementHandle(eid, self.model)
                if eeh.IsValid():
                    r = eeh.GetElementDescr().el.hdr.dhdr.range
                    xs += [r.xlowlim, r.xhighlim]
                    ys += [r.ylowlim, r.yhighlim]
            except Exception:  # noqa: BLE001
                pass
        vs = IViewManager.GetActiveViewSet()
        vp = vs.GetSelectedViewport() if vs else None
        if not xs or vp is None:
            return False
        vi = vp.GetViewInfo()
        d, o = vi.GetDelta(), vi.GetOrigin()
        w = max((max(xs) - min(xs)) * margin, 1.0)
        h = max((max(ys) - min(ys)) * margin, 1.0)
        aspect = d.x / d.y if d.y else 1.0
        if w / h > aspect:
            h = w / aspect
        else:
            w = h * aspect
        cx, cy = (min(xs) + max(xs)) / 2.0, (min(ys) + max(ys)) / 2.0
        vi.SetGeometry(DPoint3d(cx - w / 2.0, cy - h / 2.0, o.z), DPoint3d(w, h, d.z), vi.GetRotation())
        vp.SynchWithViewInfo(True, True)
        return True


def rounded_rect(cx, cy, w, h, r, seg=4):
    pts = []
    for x, y, a0 in ((cx + w / 2 - r, cy + h / 2 - r, 0), (cx - w / 2 + r, cy + h / 2 - r, 90),
                     (cx - w / 2 + r, cy - h / 2 + r, 180), (cx + w / 2 - r, cy - h / 2 + r, 270)):
        for i in range(seg + 1):
            a = math.radians(a0 + 90.0 * i / seg)
            pts.append(DPoint3d(x + r * math.cos(a), y + r * math.sin(a), 0.0))
    pts.append(DPoint3d(pts[0].x, pts[0].y, 0.0))
    return pts


def circle_pts(cx, cy, r, seg=16):
    pts = [DPoint3d(cx + r * math.cos(2 * math.pi * i / seg), cy + r * math.sin(2 * math.pi * i / seg), 0.0)
           for i in range(seg)]
    pts.append(DPoint3d(pts[0].x, pts[0].y, 0.0))
    return pts


def speed_item(a, feature):
    return ("VDOT_SpeedLimit", {
        "Feature": feature, "Route": a.get("ROUTE_COMMON_NAME"), "Direction": a.get("LOC_COMP_DIRECTIONALITY_NAME"),
        "CarSpeedLimit_MPH": a.get("CAR_SPEED_LIMIT"), "TruckSpeedLimit_MPH": a.get("TRUCK_SPEED_LIMIT"),
        "RouteType": a.get("RTE_TYPE_NM"), "SpeedZoneType": a.get("SPEEDZONE_TYPE_DSC"),
        "Authority": a.get("AUTHORITY_DSC"), "FromLocation": a.get("START_LABEL"), "ToLocation": a.get("END_LABEL"),
        "Jurisdiction": a.get("FROM_JURISDICTION"), "District": a.get("FROM_DISTRICT"),
        "SourceObjectId": a.get("OBJECTID"), "Source": SERVICE_URL})


def fc_item(a, cid, feature):
    return ("VDOT_FunctionalClass", {
        "Feature": feature, "Route": fc_route_label(a), "RouteId": a.get("RTE_NM"), "FunctionalClassId": cid,
        "FunctionalClass": FC_CLASSES[cid][0],
        "SourceDescription": a.get("FUNCT_CLASS_DESC") or a.get("TMPD_FUNCTIONAL_CLASS_DSC"),
        "JurisdictionNo": a.get("JURIS_NO"), "SourceObjectId": a.get("OBJECTID"), "Source": FC_URL})


def vol_item(f, feature, year):
    a = f.get("attributes") or {}
    adt = a.get("ADT") or 0
    date = a.get("DATA_DATE")
    if isinstance(date, (int, float)):
        date = datetime.fromtimestamp(date / 1000.0, timezone.utc).strftime("%Y-%m-%d")
    return ("VDOT_TrafficVolume", {
        "Feature": feature, "Route": vol_route(a), "Direction": a.get("LOC_COMP_DIRECTIONALITY_NAME"),
        "ADT": adt or None, "AAWDT": a.get("AAWDT"), "ADTQuality": a.get("ADT_QUALITY"),
        "VolumeClass": vol_info(vol_class(adt))[0].replace("–", "-"), "TruckPercent": vol_truck_pct(a),
        "FromMP": a.get("ROUTE_FROM_MEASURE"), "ToMP": a.get("ROUTE_TO_MEASURE"), "Miles": round(vol_miles(f), 3),
        "FromLocation": a.get("START_LABEL"), "ToLocation": a.get("END_LABEL"),
        "Jurisdiction": a.get("FROM_JURISDICTION"), "DataYear": year, "DataDate": date,
        "SourceObjectId": a.get("OBJECTID"), "Source": dict(VOL_SOURCES).get(year, VOL_URL)})


class SpeedPlotter:
    """Turns REST features into MicroStation geometry."""

    def __init__(self, dgn, opts):
        self.g = dgn
        self.o = opts
        upm = dgn.uor_per_master()
        self.W = opts["sign_width"] * upm
        self.H = self.W * SIGN_ASPECT
        self.WHITE = dgn.color((255, 255, 255))
        self.BLACK = dgn.color((0, 0, 0))
        prefix = opts["level_prefix"].strip() or "VDOT_SPEED"
        self.lv_zone = dgn.level(prefix + "_ZONES")
        self.lv_start = dgn.level(prefix + "_SIGN_START")
        self.lv_end = dgn.level(prefix + "_SIGN_END")
        self.lv_label = dgn.level(prefix + "_LABELS")
        self.created = []
        self.upm = upm
        self.boxes = []      # placed sign rectangles, used to avoid overlaps
        self.placed = []     # (is_end, speed, x, y) of placed signs, used to drop duplicates

    def _slot(self, px, py, is_end):
        """First sign position near (px, py) that doesn't overlap an existing sign."""
        W, H = self.W, self.H
        gap = W * 0.15
        pref = -1.0 if is_end else 1.0
        if self.o["stagger"]:
            cols = [0.6 * pref, -0.6 * pref, 1.8 * pref, -1.8 * pref, 3.0 * pref, -3.0 * pref]
        else:
            cols = [0.0, 1.2, -1.2, 2.4, -2.4]
        cand = None
        for row in range(5):
            cy = py + W * 0.6 + H / 2.0 + row * (H + gap)
            for k in cols:
                cx = px + k * W
                box = (cx - W / 2 - gap / 2, cy - H / 2 - gap / 2, cx + W / 2 + gap / 2, cy + H / 2 + gap / 2)
                cand = (cx, cy, box)
                if not any(box[0] < b[2] and box[2] > b[0] and box[1] < b[3] and box[3] > b[1]
                           for b in self.boxes):
                    self.boxes.append(box)
                    return cx, cy
        self.boxes.append(cand[2])
        return cand[0], cand[1]

    # R2-1 START / END sign as a single cell
    def sign(self, px, py, speed, is_end, attrs=None):
        for e, s, x, y in self.placed:
            if e == is_end and s == speed and math.hypot(x - px, y - py) < self.W * 1.5:
                return
        self.placed.append((is_end, speed, px, py))
        W, H, B, Wh = self.W, self.H, self.BLACK, self.WHITE
        lv = self.lv_end if is_end else self.lv_start
        cx, cy = self._slot(px, py, is_end)
        kids = [
            self.g.linestring([DPoint3d(px, py, 0), DPoint3d(cx, cy - H / 2.0, 0)], Wh, 3, lv),
            self.g.shape(circle_pts(px, py, W * 0.07), B, 1, lv, fill=Wh),
            self.g.shape(rounded_rect(cx, cy, W, H, W * 0.06), B, 1, lv, fill=Wh),
            self.g.shape(rounded_rect(cx, cy, W * 0.92, H * 0.935, W * 0.04), B, 3, lv),
        ]
        if is_end:
            kids += [
                self.g.shape(rounded_rect(cx, cy + H * 0.32, W * 0.80, H * 0.20, W * 0.02), B, 0, lv, fill=B),
                self.g.text("END", cx, cy + H * 0.32, H * 0.13, Wh, lv),
                self.g.text("SPEED LIMIT", cx, cy + H * 0.12, H * 0.09, B, lv),
                self.g.text(str(speed), cx, cy - H * 0.18, H * 0.32, B, lv),
            ]
        else:
            kids += [
                self.g.text("SPEED", cx, cy + H * 0.30, H * 0.14, B, lv),
                self.g.text("LIMIT", cx, cy + H * 0.10, H * 0.14, B, lv),
                self.g.text(str(speed), cx, cy - H * 0.20, H * 0.34, B, lv),
            ]
        name = "VDOT_SPD_END" if is_end else "VDOT_SPD_START"
        self.created.append(self.g.cell(name, DPoint3d(px, py, 0), kids,
                                        speed_item(attrs or {}, "END sign" if is_end else "START sign")))

    @staticmethod
    def _inward(pts, dist):
        """Point `dist` along a polyline from its first vertex (capped at 40% of its length)."""
        segs = [math.hypot(b.x - a.x, b.y - a.y) for a, b in zip(pts, pts[1:])]
        dist = min(dist, sum(segs) * 0.4)
        for (a, b), L in zip(zip(pts, pts[1:]), segs):
            if L >= dist and L > 0:
                t = dist / L
                return a.x + (b.x - a.x) * t, a.y + (b.y - a.y) * t
            dist -= L
        return pts[0].x, pts[0].y

    def plot(self, features, on_progress=None):
        o = self.o
        prepared = []
        for f in features:
            attrs = f.get("attributes") or {}
            paths = []
            for path in (f.get("geometry") or {}).get("paths", []):
                pts = [p for p in (self.g.ll_to_uor(c[0], c[1]) for c in path) if p is not None]
                if len(pts) >= 2:
                    paths.append(pts)
            if paths:
                prepared.append((attrs, paths))

        # Index zone end points so touching zones can be detected. Only zones on the same route and
        # direction count, so a parallel carriageway can't suppress the other side's signs.
        snap = self.upm * 30.0
        nodes = {}

        def rkey(a):
            return (a.get("ROUTE_COMMON_NAME") or "", a.get("LOC_COMP_DIRECTIONALITY_NAME") or "")

        for i, (a, paths) in enumerate(prepared):
            for p in (paths[0][0], paths[-1][-1]):
                nodes.setdefault((rkey(a), round(p.x / snap), round(p.y / snap)), []).append(
                    (i, a.get("CAR_SPEED_LIMIT") or 0))

        def neighbours(p, i):
            k, kx, ky = rkey(prepared[i][0]), round(p.x / snap), round(p.y / snap)
            return [s for dx in (-1, 0, 1) for dy in (-1, 0, 1)
                    for j, s in nodes.get((k, kx + dx, ky + dy), []) if j != i]

        n = len(prepared)
        for i, (a, paths) in enumerate(prepared):
            speed = a.get("CAR_SPEED_LIMIT") or 0
            line_rgb = speed_rgb(speed) if o["color_by_speed"] else (255, 255, 255)
            line_col = self.g.color(line_rgb)

            if o["draw_lines"]:
                for pts in paths:
                    for k in range(0, len(pts) - 1, MAX_LINESTRING_PTS - 1):
                        chunk = pts[k:k + MAX_LINESTRING_PTS]
                        if len(chunk) >= 2:
                            self.created.append(self.g.add(
                                self.g.linestring(chunk, line_col, o["line_weight"], self.lv_zone),
                                speed_item(a, "Speed zone")))

            if o["labels"]:
                longest = max(paths, key=len)
                mid = longest[len(longest) // 2]
                label = "%s - %d MPH" % (a.get("ROUTE_COMMON_NAME") or "", speed)
                self.created.append(self.g.add(self.g.text(
                    label, mid.x, mid.y + self.H * 0.25, self.H * 0.12, line_col, self.lv_label, bold=False),
                    speed_item(a, "Label")))

            if on_progress and (i % 10 == 0 or i == n - 1):
                on_progress(i + 1, n)

        # Signs: no sign where the same limit continues; at a change in limit each side gets a START
        # sign set just inside its own zone; END signs only where a zone ends with no zone after it.
        inset = self.W * 0.35
        for i, (a, paths) in enumerate(prepared):
            speed = a.get("CAR_SPEED_LIMIT") or 0
            for is_last, pts in ((False, paths[0]), (True, list(reversed(paths[-1])))):
                nb = neighbours(pts[0], i)
                if speed in nb:
                    continue
                x, y = self._inward(pts, inset)
                if nb:
                    if o["start_signs"]:
                        self.sign(x, y, speed, False, a)
                    if is_last and o["end_signs"] and not o["skip_end_at_start"]:
                        self.sign(x, y, speed, True, a)
                elif is_last:
                    if o["end_signs"]:
                        self.sign(x, y, speed, True, a)
                elif o["start_signs"]:
                    self.sign(x, y, speed, False, a)
        return len(prepared)


def project_paths(dgn, feature):
    paths = []
    for path in (feature.get("geometry") or {}).get("paths", []):
        pts = [p for p in (dgn.ll_to_uor(c[0], c[1]) for c in path) if p is not None]
        if len(pts) >= 2:
            paths.append(pts)
    return paths


def along_label_pos(paths, txt, h, placed, spacing=60):
    """(x, y, angle) for text sitting just above the middle of the longest path, or None if it
    doesn't fit or the same text was already placed within spacing * h."""
    best, best_len, best_seg = None, 0.0, None
    for pts in paths:
        seg = [math.hypot(b.x - a.x, b.y - a.y) for a, b in zip(pts, pts[1:])]
        if sum(seg) > best_len:
            best, best_len, best_seg = pts, sum(seg), seg
    if best is None or best_len < len(txt) * h * 0.6:
        return None
    half, i = best_len / 2.0, 0
    while i < len(best_seg) - 1 and half > best_seg[i]:
        half -= best_seg[i]
        i += 1
    a, b = best[i], best[i + 1]
    t = half / best_seg[i] if best_seg[i] else 0.0
    x, y = a.x + (b.x - a.x) * t, a.y + (b.y - a.y) * t
    for px, py in placed.get(txt, ()):
        if math.hypot(px - x, py - y) < h * spacing:
            return None
    placed.setdefault(txt, []).append((x, y))
    ang = math.atan2(b.y - a.y, b.x - a.x)
    if ang > math.pi / 2:
        ang -= math.pi
    elif ang <= -math.pi / 2:
        ang += math.pi
    return x - math.sin(ang) * h * 1.1, y + math.cos(ang) * h * 1.1, ang


class FcPlotter:
    """Draws functional-classification centerlines colour-coded by class, one level per class."""

    def __init__(self, dgn, opts):
        self.g = dgn
        self.o = opts
        self.prefix = opts["level_prefix"].strip() or "VDOT_FC"
        self._lv = {}
        self._placed = {}
        self._lv_label = None
        self.text_h = opts.get("text_size", 0) * dgn.uor_per_master()
        self.box = None
        self._paths = []
        self.created = []

    def label(self, attrs, cid, paths, col):
        """Route + class label at the middle of the longest path, rotated along the road."""
        h = self.text_h
        if h <= 0:
            return
        route = fc_route_label(attrs)
        name = FC_CLASSES[cid][0]
        txt = "%s  %s" % (route, name) if route else name
        pos = along_label_pos(paths, txt, h, self._placed)
        if pos is None:
            return
        x, y, ang = pos
        if self._lv_label is None:
            self._lv_label = self.g.level(self.prefix + "_LABELS")
        self.created.append(self.g.add(self.g.text(txt, x, y, h, col, self._lv_label, bold=False, angle=ang),
                                       fc_item(attrs, cid, "Label")))

    def level(self, cid):
        if cid not in self._lv:
            import re
            label = re.sub(r"[^A-Za-z0-9]+", "_", FC_CLASSES[cid][0]).strip("_")
            self._lv[cid] = self.g.level("%s_%02d_%s" % (self.prefix, cid, label))
        return self._lv[cid]

    def plot(self, features, on_progress=None):
        o = self.o
        n, drawn, used = len(features), 0, {}
        # Draw lower classes first so arterials sit on top in the display order
        order = sorted(range(n), key=lambda i: -(fc_class_id(features[i]["attributes"]) % 10 or 9))
        for k, i in enumerate(order):
            f = features[i]
            cid = fc_class_id(f.get("attributes") or {})
            name, rgb, weight, style = FC_CLASSES[cid]
            w = weight + o["weight_offset"] if o["weight_by_class"] else o["line_weight"]
            col = self.g.color(rgb)
            lv = self.level(cid)
            item = fc_item(f.get("attributes") or {}, cid, "Line")
            paths = project_paths(self.g, f)
            for pts in paths:
                self._grow(pts)
                self._paths.append([(q.x, q.y) for q in pts])
                for s in range(0, len(pts) - 1, MAX_LINESTRING_PTS - 1):
                    chunk = pts[s:s + MAX_LINESTRING_PTS]
                    if len(chunk) >= 2:
                        self.created.append(self.g.add(self.g.linestring(
                            chunk, col, max(0, min(31, w)), lv, style if o["dash_ramps"] else 0), item))
            if paths:
                drawn += 1
                used[cid] = used.get(cid, 0) + 1
                if o.get("labels"):
                    self.label(f.get("attributes") or {}, cid, paths, col)
            if on_progress and (k % 25 == 0 or k == n - 1):
                on_progress(k + 1, n)
        if o["legend"] and used:
            self.legend(sorted(used))
        return drawn

    def legend(self, cids):
        """Legend cell in the open space nearest the plotted roads (sized from the text size)."""
        if self.box is None:
            return
        h = self.text_h if self.text_h > 0 else max(self.box[2] - self.box[0], self.box[3] - self.box[1]) / 250.0
        u = h / 0.55
        row = u * 1.6
        bw, bh = u * 17, row * (len(cids) + 1.6)
        lv = self.g.level(self.prefix + "_LEGEND")
        white, black = self.g.color((255, 255, 255)), self.g.color((0, 0, 0))
        x0, y0 = self._place(bw, bh, h)
        kids = [self.g.shape(rounded_rect(x0 + bw / 2, y0 - bh / 2, bw, bh, u * 0.4), black, 1, lv, fill=white),
                self.g.text("FUNCTIONAL CLASSIFICATION", x0 + bw / 2, y0 - row * 0.7, u * 0.62, black, lv)]
        for r, cid in enumerate(cids):
            name, rgb, weight, style = FC_CLASSES[cid]
            y = y0 - row * (r + 1.7)
            kids.append(self.g.linestring([DPoint3d(x0 + u, y, 0), DPoint3d(x0 + u * 4, y, 0)],
                                          self.g.color(rgb), max(weight, 2), lv,
                                          style if self.o["dash_ramps"] else 0))
            kids.append(self.g.text(name, x0 + u * 4.8, y, u * 0.55, black, lv, bold=False, left=True))
        self.created.append(self.g.cell("VDOT_FC_LEGEND", DPoint3d(x0, y0, 0), kids, ("VDOT_FunctionalClass", {
            "Feature": "Legend", "FunctionalClass": "; ".join(FC_CLASSES[c][0] for c in cids), "Source": FC_URL})))


def rect_pts(x0, y0, x1, y1):
    return [DPoint3d(x0, y0, 0), DPoint3d(x1, y0, 0), DPoint3d(x1, y1, 0), DPoint3d(x0, y1, 0), DPoint3d(x0, y0, 0)]


class VolPlotter:
    """Draws traffic-volume segments colour-coded by ADT class, with ADT labels, a legend and a
    milepost table placed beside the plotted roads."""
    LEVEL_NAMES = ["LT_1K", "1K_5K", "5K_10K", "10K_20K", "20K_40K", "40K_80K", "80K_PLUS"]
    # (header, width in text heights)
    TABLE_COLS = [("ROUTE", 14), ("FROM MP", 6.5), ("TO MP", 6.5), ("MILES", 5.5), ("ADT", 8.5), ("TRUCK %", 6.5)]

    def __init__(self, dgn, opts):
        self.g = dgn
        self.o = opts
        self.prefix = opts["level_prefix"].strip() or "VDOT_VOL"
        self._lv = {}
        self._placed = {}
        self._lv_label = None
        self.text_h = opts.get("text_size", 0) * dgn.uor_per_master()
        self.box = None
        self._paths = []
        self.created = []

    def level(self, ci):
        if ci not in self._lv:
            name = "0_NO_COUNT" if ci < 0 else "%d_%s" % (ci + 1, self.LEVEL_NAMES[ci])
            self._lv[ci] = self.g.level("%s_%s" % (self.prefix, name))
        return self._lv[ci]

    def _grow(self, pts):
        xs = [p.x for p in pts]
        ys = [p.y for p in pts]
        b = (min(xs), min(ys), max(xs), max(ys))
        self.box = b if self.box is None else (min(self.box[0], b[0]), min(self.box[1], b[1]),
                                               max(self.box[2], b[2]), max(self.box[3], b[3]))

    def plot(self, features, on_progress=None):
        o = self.o
        n, drawn, used, rows = len(features), 0, set(), []
        # Low volumes first so busy roads draw on top
        order = sorted(range(n), key=lambda i: (features[i].get("attributes") or {}).get("ADT") or 0)
        for k, i in enumerate(order):
            f = features[i]
            a = f.get("attributes") or {}
            adt = a.get("ADT") or 0
            ci = vol_class(adt)
            _name, rgb, weight = vol_info(ci)
            w = weight + o.get("weight_offset", 0) if o["weight_by_volume"] else o["line_weight"]
            col = self.g.color(rgb)
            lv = self.level(ci)
            item = vol_item(f, "Line", o.get("year", ""))
            paths = project_paths(self.g, f)
            for pts in paths:
                self._grow(pts)
                self._paths.append([(q.x, q.y) for q in pts])
                for s in range(0, len(pts) - 1, MAX_LINESTRING_PTS - 1):
                    chunk = pts[s:s + MAX_LINESTRING_PTS]
                    if len(chunk) >= 2:
                        self.created.append(self.g.add(self.g.linestring(chunk, col, max(0, min(31, w)), lv), item))
            if paths:
                drawn += 1
                used.add(ci)
                rows.append(f)
                if o.get("labels") and self.text_h > 0:
                    self.label(a, adt, paths, col, vol_item(f, "Label", o.get("year", "")))
            if on_progress and (k % 25 == 0 or k == n - 1):
                on_progress(k + 1, n)
        cids = sorted(used, key=lambda c: (c < 0, c)) if o["legend"] else []
        self.key_block(cids, rows if o.get("table") else [])
        return drawn

    def label(self, a, adt, paths, col, item=None):
        h = self.text_h
        route = vol_route(a)
        txt = ("%s  %s ADT" % (route, "{:,}".format(adt)) if adt else "%s  no count" % route).strip()
        pos = along_label_pos(paths, txt, h, self._placed, 40)
        if pos is None:
            return
        if self._lv_label is None:
            self._lv_label = self.g.level(self.prefix + "_LABELS")
        x, y, ang = pos
        self.created.append(self.g.add(self.g.text(txt, x, y, h, col, self._lv_label, bold=False, angle=ang),
                                       item))

    def key_block(self, cids, feats):
        """ADT legend and milepost table drawn as one block, placed in the nearest open space beside the
        plotted roads. Long tables wrap into side-by-side continuation blocks."""
        if self.box is None or not (cids or feats):
            return
        h = self.text_h if self.text_h > 0 else max(self.box[2] - self.box[0], self.box[3] - self.box[1]) / 250.0
        rh, lrh = h * 2.0, h * 1.7
        cols = self.TABLE_COLS
        tw = sum(c[1] for c in cols) * h if feats else h * 20
        ncol = 2 if feats and len(cids) > 1 else 1
        lrows = -(-len(cids) // ncol)
        leg_h = lrows * lrh + h * 0.8 if cids else 0.0
        rows = sorted(feats, key=lambda f: (vol_route(f["attributes"]),
                                            f["attributes"].get("ROUTE_FROM_MEASURE") or 0))
        per = max(20, int((self.box[3] - self.box[1] - leg_h) / rh) - 2)
        chunks = [rows[s:s + per] for s in range(0, len(rows), per)] or [[]]
        heights = [rh + (leg_h if b == 0 else 0) + ((len(c) + 1) * rh if c else 0) for b, c in enumerate(chunks)]
        gap = h * 3
        x0, y0 = self._place(len(chunks) * tw + (len(chunks) - 1) * gap, max(heights), h)

        lv = self.g.level(self.prefix + "_TABLE")
        white, black = self.g.color((255, 255, 255)), self.g.color((0, 0, 0))
        grid = self.g.color((170, 170, 170))
        title = "TRAFFIC VOLUME - ADT %s" % self.o.get("year", "")

        def mp(v):
            return "%.2f" % v if v is not None else "-"

        for b, chunk in enumerate(chunks):
            bx, by = x0 + b * (tw + gap), y0
            bottom = by - heights[b]
            kids = [self.g.shape(rect_pts(bx, bottom, bx + tw, by), black, 2, lv, fill=white),
                    self.g.text(title + ("  (cont.)" if b else ""), bx + tw / 2, by - rh * 0.5, h, black, lv)]
            ty = by - rh
            if b == 0 and cids:
                kids.append(self.g.linestring([DPoint3d(bx, ty, 0), DPoint3d(bx + tw, ty, 0)], grid, 0, lv))
                for k, ci in enumerate(cids):
                    name, rgb, weight = vol_info(ci)
                    lx = bx + (k // lrows) * (tw / ncol) + h * 0.8
                    ly = ty - h * 0.4 - lrh * (k % lrows + 0.5)
                    kids.append(self.g.linestring([DPoint3d(lx, ly, 0), DPoint3d(lx + h * 3, ly, 0)],
                                                  self.g.color(rgb), max(weight, 2), lv))
                    kids.append(self.g.text(name.replace("–", "-"), lx + h * 3.8, ly, h * 0.8, black, lv,
                                            bold=False, left=True))
                ty -= leg_h
            if chunk:
                kids.append(self.g.shape(rect_pts(bx, ty - rh, bx + tw, ty), black, 0, lv, fill=black))
                cx = bx
                for c, (name, cw) in enumerate(cols):
                    kids.append(self.g.text(name, cx + cw * h / 2, ty - rh * 0.5, h * 0.8, white, lv))
                    if c:
                        kids.append(self.g.linestring([DPoint3d(cx, ty - rh, 0), DPoint3d(cx, bottom, 0)],
                                                      grid, 0, lv))
                    cx += cw * h
            for r, f in enumerate(chunk):
                a = f["attributes"]
                y = ty - rh * (r + 1.5)
                adt = a.get("ADT") or 0
                truck = vol_truck_pct(a)
                vals = [vol_route(a), mp(a.get("ROUTE_FROM_MEASURE")), mp(a.get("ROUTE_TO_MEASURE")),
                        "%.2f" % vol_miles(f), "{:,}".format(adt) if adt else "-",
                        "%.1f" % truck if truck is not None else "-"]
                if r:
                    kids.append(self.g.linestring([DPoint3d(bx, y + rh / 2, 0), DPoint3d(bx + tw, y + rh / 2, 0)],
                                                  grid, 0, lv))
                cx = bx
                for c, ((_name, cw), v) in enumerate(zip(cols, vals)):
                    if c == 0:
                        kids.append(self.g.text(v, cx + h * 0.5, y, h * 0.8, black, lv, bold=False, left=True))
                    elif c == 4:
                        col = self.g.color(vol_info(vol_class(adt))[1])
                        kids.append(self.g.shape(rect_pts(cx + h * 0.5, y - h * 0.45, cx + h * 1.9, y + h * 0.45),
                                                 col, 0, lv, fill=col))
                        kids.append(self.g.text(v, cx + (cw * h + h * 2.0) / 2, y, h * 0.8, black, lv, bold=False))
                    else:
                        kids.append(self.g.text(v, cx + cw * h / 2, y, h * 0.8, black, lv, bold=False))
                    cx += cw * h
            year = self.o.get("year", "")
            self.created.append(self.g.cell("VDOT_VOL_TABLE", DPoint3d(bx, by, 0), kids, ("VDOT_TrafficVolume", {
                "Feature": "Table", "Route": "; ".join(sorted({vol_route(f["attributes"]) for f in chunk})),
                "FromMP": min((f["attributes"].get("ROUTE_FROM_MEASURE") for f in chunk
                               if f["attributes"].get("ROUTE_FROM_MEASURE") is not None), default=None),
                "ToMP": max((f["attributes"].get("ROUTE_TO_MEASURE") for f in chunk
                             if f["attributes"].get("ROUTE_TO_MEASURE") is not None), default=None),
                "Miles": round(sum(vol_miles(f) for f in chunk), 3) if chunk else None,
                "DataYear": year, "Source": dict(VOL_SOURCES).get(year, VOL_URL)})))

    def _place(self, W, H, h):
        """Top-left corner for a W x H block in the open space nearest the plotted roads (roads are
        rasterised onto a coarse grid; candidates that touch a road are rejected)."""
        bx0, by0, bx1, by1 = self.box
        m = h * 3
        fallback = (bx1 + m, by1)
        pad = max(W, H) + m * 2
        X0, Y0 = bx0 - pad, by0 - pad
        cs = max(h, max(bx1 - bx0, by1 - by0, 1.0) / 400.0 + 2 * pad / 400.0)
        nx = int((bx1 - bx0 + 2 * pad) / cs) + 2
        ny = int((by1 - by0 + 2 * pad) / cs) + 2
        occ = bytearray(nx * ny)
        for pts in self._paths:
            for (ax, ay), (qx, qy) in zip(pts, pts[1:] or pts):
                steps = max(1, int(math.hypot(qx - ax, qy - ay) / (cs * 0.5)))
                for k in range(steps + 1):
                    t = k / steps
                    i, j = int((ax + (qx - ax) * t - X0) / cs), int((ay + (qy - ay) * t - Y0) / cs)
                    if 0 <= i < nx and 0 <= j < ny:
                        occ[j * nx + i] = 1
        if not any(occ):
            return fallback
        # Prefix sums for O(1) "is this rectangle empty" tests
        S = [[0] * (nx + 1) for _ in range(ny + 1)]
        for j in range(ny):
            row, prev, cur, run = occ[j * nx:(j + 1) * nx], S[j], S[j + 1], 0
            for i in range(nx):
                run += row[i]
                cur[i + 1] = prev[i + 1] + run
        # Grid distance (in cells) to the nearest road
        dist = [-1] * (nx * ny)
        q = collections.deque()
        for c in range(nx * ny):
            if occ[c]:
                dist[c] = 0
                q.append(c)
        while q:
            c = q.popleft()
            i, j, d = c % nx, c // nx, dist[c] + 1
            for di, dj in ((1, 0), (-1, 0), (0, 1), (0, -1), (1, 1), (1, -1), (-1, 1), (-1, -1)):
                ii, jj = i + di, j + dj
                if 0 <= ii < nx and 0 <= jj < ny and dist[jj * nx + ii] < 0:
                    dist[jj * nx + ii] = d
                    q.append(jj * nx + ii)
        wc, hc, mc = int(math.ceil(W / cs)), int(math.ceil(H / cs)), int(math.ceil(m / cs))
        step = max(1, max(nx, ny) // 90)
        bs = max(1, (wc + hc) // 60)
        cx0, cy0 = ((bx0 + bx1) / 2 - X0) / cs, ((by0 + by1) / 2 - Y0) / cs
        best = None
        for j in range(mc, ny - hc - mc, step):
            for i in range(mc, nx - wc - mc, step):
                i0, j0, i1, j1 = i - mc, j - mc, i + wc + mc, j + hc + mc
                if S[j1][i1] - S[j0][i1] - S[j1][i0] + S[j0][i0]:
                    continue
                d = min(min(dist[j * nx + ii], dist[(j + hc - 1) * nx + ii]) for ii in range(i, i + wc, bs))
                d = min(d, min(min(dist[jj * nx + i], dist[jj * nx + i + wc - 1]) for jj in range(j, j + hc, bs)))
                key = (d, math.hypot(i + wc / 2 - cx0, j + hc / 2 - cy0))
                if best is None or key < best[0]:
                    best = (key, i, j)
        if best is None:
            return fallback
        return X0 + best[1] * cs, Y0 + (best[2] + hc) * cs


# The FC legend uses the same "open space beside the roads" placement as the volume table.
FcPlotter._grow = VolPlotter._grow
FcPlotter._place = VolPlotter._place

# --------------------------------------------------------------------------- #
# VDOT Milepost Labeler engine (LRS half-mile reference annotations)
# Merged from "Vdot Milepost Labeler.py" - official VDOT LRS routes / county polygons,
# calibrated .0 / .5 measure events, native cells with item-type metadata.
# --------------------------------------------------------------------------- #
def load_bentley():
    """The MSPy names the milepost engine needs are star-imported above; just verify them."""
    missing = [n for n in ("BentleyStatus", "DPoint2d", "DPoint3d", "ReprojectStatus", "RotMatrix", "ECValue",
                           "BaseGCS", "CustomItemHost", "CustomProperty", "DgnColorMap", "DgnFontManager",
                           "DgnGCS", "DgnSaveReason", "EditElementHandle", "ElementHandle",
                           "ElementPropertiesSetter", "IntColorDef", "ITxnManager", "ItemTypeLibrary",
                           "LEVEL_NULL_CODE", "LEVEL_NULL_ID", "LineStringHandler", "NormalCellHeaderHandler",
                           "ParagraphProperties", "RunProperties", "ShapeHandler", "TextBlock",
                           "TextBlockProperties", "TextBlockToElementResult", "TextElemHandler",
                           "TextElementJustification", "ISessionMgr", "PyCadInputQueue") if n not in globals()]
    if missing:
        raise RuntimeError("MicroStation Python API is missing: " + ", ".join(missing))


PORTAL = "https://virginiaroads-vdot.opendata.arcgis.com/"


ROUTES = ("https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/"
          "services/LRS_Route_Master/FeatureServer/0")


COUNTIES = ("https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/"
            "services/VA_Jurisdictions/FeatureServer/0")


GUIDE = "https://storymaps.arcgis.com/stories/e510fe912a14445ea273a5269f8f9280"


TOOL_ID = "VirginiaCountyLRS/1"


MEASURE_EPS = 1e-8


XY_EPS = 0.0  # Exact source-coordinate identity; do not merge nearby distinct anchors/gaps.


ROUTE_FIELDS = (
    "OBJECTID", "RTE_NM", "RTE_NBR", "RTE_COMMON_NM", "RTE_CATEGORY_NM",
    "RTE_TYPE_NM", "RTE_TYPE_MODIFIER_NM", "RTE_DIRECTION_CD",
    "RTE_SIGNED_DIRECTION_CD", "RTE_PRIME_DIRECTION_CD", "RTE_JURIS_PROPER_NM",
    "RTE_MEASURE_SYSTEM_CD", "LRM_CURRENCY_DT",
)


COUNTY_FIELDS = ("OBJECTID", "NAME", "NAMELSAD", "JURISTYPE", "GEOID",
                 "JURIS_CODE", "LASTUPDATE")


class DataError(RuntimeError):
    pass


class Cancelled(RuntimeError):
    pass


def check_cancel(cancel):
    if cancel is not None and cancel.is_set():
        raise Cancelled("Cancelled; no DGN elements were changed.")


def natural_key(value):
    return tuple((1, int(p)) if p.isdigit() else (0, p.casefold())
                 for p in re.split(r"(\d+)", str(value)))


def sql_string(value):
    return "'" + str(value).replace("'", "''") + "'"


def half_miles(begin, end):
    if not all(math.isfinite(v) for v in (begin, end)) or begin > end:
        raise DataError("Invalid LRS measure range.")
    first = int((Decimal(str(begin)) * 2).to_integral_value(rounding=ROUND_CEILING))
    last = int((Decimal(str(end)) * 2).to_integral_value(rounding=ROUND_FLOOR))
    return [n / 2 for n in range(first, last + 1)]


def valid_m(value):
    return isinstance(value, (int, float)) and math.isfinite(value) and value > -1e30


def interpolate(a, b, fraction):
    if fraction == 0:
        return tuple(a)
    if fraction == 1:
        return tuple(b)
    m = a[2] + fraction * (b[2] - a[2]) if valid_m(a[2]) and valid_m(b[2]) else None
    return (a[0] + fraction * (b[0] - a[0]),
            a[1] + fraction * (b[1] - a[1]), m)


def distance(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])


def polygon_from_esri(rings):
    """ArcGIS exterior rings are clockwise; interiors are counterclockwise."""
    exteriors, holes = [], []
    for ring in rings:
        if len(ring) < 4 or ring[0][:2] != ring[-1][:2]:
            raise DataError("County has an unclosed or incomplete polygon ring.")
        area = sum(a[0] * b[1] - b[0] * a[1] for a, b in zip(ring, ring[1:]))
        polygon = Polygon([v[:2] for v in ring])
        if not polygon.is_valid or polygon.area == 0:
            raise DataError("Invalid county ring: " + explain_validity(polygon))
        (exteriors if area < 0 else holes).append(polygon)
    if not exteriors:
        raise DataError("No clockwise exterior ring in the official county geometry.")
    assigned = [[] for _ in exteriors]
    for hole in holes:
        containers = [i for i, outer in enumerate(exteriors) if outer.covers(hole)]
        if not containers:
            raise DataError("County polygon has an interior ring without an exterior.")
        owner = min(containers, key=lambda i: exteriors[i].area)
        assigned[owner].append(list(hole.exterior.coords))
    result = MultiPolygon([Polygon(p.exterior.coords, assigned[i])
                           for i, p in enumerate(exteriors)])
    if not result.is_valid:
        raise DataError("Invalid county polygon: " + explain_validity(result))
    return result


def lines_in(geometry):
    if geometry.is_empty:
        return []
    if geometry.geom_type == "LineString":
        return [geometry]
    if geometry.geom_type in ("MultiLineString", "GeometryCollection"):
        return [line for part in geometry.geoms for line in lines_in(part)]
    return []  # Point-only contacts are not drawable county road portions.


def merge_intervals(intervals):
    result = []
    for lo, hi in sorted(intervals):
        if result and lo <= result[-1][1] + MEASURE_EPS:
            result[-1] = (result[-1][0], max(result[-1][1], hi))
        else:
            result.append((lo, hi))
    return result


def within_intervals(value, intervals):
    return any(a - MEASURE_EPS <= value <= b + MEASURE_EPS for a, b in intervals)


@dataclass
class Event:
    measure: float
    xy: tuple
    tangent: tuple
    path: int
    segment: int


@dataclass
class Plan:
    county: dict
    route: dict
    roads: list
    events: list
    intervals: list
    begin: float
    end: float
    sources: dict
    omissions: list = field(default_factory=list)
    county_rings: list = field(default_factory=list)


def parse_paths(geometry):
    if not geometry.get("hasM"):
        raise DataError("Route response contains no M-values. Request returnM=true; "
                        "do not use GeoJSON. Official mileposts cannot be fabricated.")
    if geometry.get("hasZ"):
        raise DataError("Unexpected XYZM schema; this version accepts authoritative XYM only.")
    paths = []
    for path in geometry.get("paths", []):
        vertices = []
        for v in path:
            if len(v) != 3 or not all(isinstance(t, (int, float)) and math.isfinite(t)
                                     for t in v[:2]):
                raise DataError("Unexpected route vertex schema; expected finite XYM.")
            vertices.append((v[0], v[1], v[2] if valid_m(v[2]) else None))
        if len(vertices) >= 2:
            paths.append(vertices)
    if not paths:
        raise DataError("Route has no usable multipart geometry.")
    return paths


def clipped_roads(paths, polygon, begin=None, end=None, cancel=None):
    roads, intervals, issues = [], [], []
    for pi, path in enumerate(paths):
        current = []
        for si, (a, b) in enumerate(zip(path, path[1:])):
            check_cancel(cancel)
            pieces = []
            if distance(a, b) > XY_EPS:
                original = LineString([a[:2], b[:2]])
                for cut in lines_in(original.intersection(polygon)):
                    fractions = sorted(original.project(Point(c), normalized=True)
                                       for c in (cut.coords[0], cut.coords[-1]))
                    f0, f1 = fractions
                    calibrated = valid_m(a[2]) and valid_m(b[2])
                    if not calibrated:
                        issues.append(f"Path {pi}, segment {si}: missing calibration.")
                        if begin is not None or end is not None:
                            raise DataError("Measure-range clipping crosses missing calibration. "
                                            "Use a calibrated route or obtain VDOT LRS data.")
                    else:
                        c0, c1 = interpolate(a, b, f0), interpolate(a, b, f1)
                        intervals.append(tuple(sorted((c0[2], c1[2]))))
                        if begin is not None or end is not None:
                            lo = begin if begin is not None else -math.inf
                            hi = end if end is not None else math.inf
                            if abs(b[2] - a[2]) <= MEASURE_EPS:
                                if not lo <= a[2] <= hi:
                                    continue
                            else:
                                q0, q1 = sorted(((lo - a[2]) / (b[2] - a[2]),
                                                 (hi - a[2]) / (b[2] - a[2])))
                                f0, f1 = max(f0, q0), min(f1, q1)
                    if f1 - f0 > 1e-12:
                        pieces.append((f0, f1, interpolate(a, b, f0), interpolate(a, b, f1)))
            for _, _, c0, c1 in sorted(pieces):
                if current and distance(current[-1], c0) <= XY_EPS:
                    current.append(c1)
                else:
                    if current:
                        roads.append(current)
                    current = [c0, c1]
            if not pieces or pieces[-1][1] < 1 - 1e-12:
                if current:
                    roads.append(current)
                    current = []
        if current:
            roads.append(current)
    return roads, merge_intervals(intervals), sorted(set(issues))


def locate_events(paths, polygon, begin, end, cancel=None):
    events, omissions = [], []
    for measure in half_miles(begin, end):
        check_cancel(cancel)
        candidates, ambiguous = [], []
        for pi, path in enumerate(paths):
            for si, (a, b) in enumerate(zip(path, path[1:])):
                if not valid_m(a[2]) or not valid_m(b[2]):
                    continue
                if not min(a[2], b[2]) - MEASURE_EPS <= measure <= max(a[2], b[2]) + MEASURE_EPS:
                    continue
                if abs(a[2] - b[2]) <= MEASURE_EPS:
                    if abs(measure - a[2]) <= MEASURE_EPS:
                        plateau = LineString([a[:2], b[:2]])
                        if plateau.intersects(polygon):
                            if distance(a, b) > XY_EPS:
                                ambiguous.append("repeated-measure plateau")
                            else:
                                candidates.append(Event(measure, a[:2], (0, 0), pi, si))
                    continue
                fraction = min(1.0, max(0.0, (measure - a[2]) / (b[2] - a[2])))
                point = interpolate(a, b, fraction)
                if not polygon.covers(Point(point[:2])):
                    continue
                if distance(a, b) <= XY_EPS:
                    if 0 < fraction < 1:
                        ambiguous.append("coincident XY with changing M (calibration discontinuity)")
                    else:
                        candidates.append(Event(measure, point[:2], (0, 0), pi, si))
                    continue
                sign = 1 if b[2] > a[2] else -1
                tangent = (sign * (b[0] - a[0]), sign * (b[1] - a[1]))
                candidates.append(Event(measure, point[:2], tangent, pi, si))
        if ambiguous:
            omissions.append({"measure": measure, "reason": "; ".join(sorted(set(ambiguous)))})
            continue
        unique = []
        for candidate in candidates:
            duplicate = next((e for e in unique if distance(e.xy, candidate.xy) <= XY_EPS), None)
            if duplicate is None:
                unique.append(candidate)
            elif duplicate.tangent == (0, 0) and candidate.tangent != (0, 0):
                unique[unique.index(duplicate)] = candidate
        if not unique:
            omissions.append({"measure": measure, "reason": "No calibrated location inside county; "
                              "route gap, outside county, or missing M-values."})
        for event in unique:
            if event.tangent == (0, 0):
                omissions.append({"measure": measure, "reason": "No valid tangent for offset at repeated vertex."})
            else:
                events.append(event)
        if len(unique) > 1:
            omissions.append({"measure": measure, "reason": f"Multiple distinct calibrated locations "
                              f"({len(unique)}); retained separately, not merged by road number."})
    return events, omissions


def road_groups(features):
    groups = {}
    for feature in features:
        a = feature["attributes"]
        key = (a["RTE_NBR"], a["RTE_CATEGORY_NM"], a["RTE_TYPE_NM"])
        groups.setdefault(key, []).append(a)
    return sorted(groups.items(), key=lambda p: (natural_key(p[0][0]), natural_key(p[0][1]),
                                                 natural_key(p[0][2])))


def select_variant(variants, route_id=None):
    matches = [a for a in variants if a["RTE_NM"] == route_id] if route_id else variants
    if len(matches) != 1:
        raise DataError("Select an explicit authoritative route ID/direction; road number is ambiguous.")
    return matches[0]


def owned_records(records, county_id, route_id):
    return [r for r in records if r.get("ToolId") == TOOL_ID and
            r.get("CountyId") == county_id and r.get("RouteId") == route_id]


class Client:
    def __init__(self, cancel=None, progress=None, timeout=30):
        self.cancel = cancel
        self.progress = progress or (lambda message: None)
        self.timeout = timeout
        self.route_meta = None
        self.county_meta = None
        self.source_info = None

    def request(self, url, **params):
        params["f"] = "json"
        body = urlencode({k: json.dumps(v) if isinstance(v, (dict, list))
                          else str(v).lower() if isinstance(v, bool) else v
                          for k, v in params.items() if v is not None}).encode("utf-8")
        for attempt in range(3):
            check_cancel(self.cancel)
            try:
                request = Request(url, body, headers={"User-Agent": TOOL_ID,
                                  "Content-Type": "application/x-www-form-urlencoded"})
                with urlopen(request, timeout=self.timeout) as response:
                    data = json.loads(response.read())
                check_cancel(self.cancel)
                if "error" in data:
                    e = data["error"]
                    raise DataError(f"{url}: ArcGIS {e.get('code')}: {e.get('message')} "
                                    + "; ".join(e.get("details", [])))
                return data
            except (HTTPError, URLError, TimeoutError) as exc:
                transient = not isinstance(exc, HTTPError) or exc.code == 429 or exc.code >= 500
                if not transient or attempt == 2:
                    raise DataError(f"Official service request failed after {attempt + 1} attempt(s): "
                                    f"{url}: {exc}") from exc
                self.progress(f"Service temporarily unavailable; retry {attempt + 2}/3: {exc}")
                if self.cancel is not None:
                    if self.cancel.wait(2 ** attempt):
                        check_cancel(self.cancel)
                else:
                    time.sleep(2 ** attempt)
            except (ValueError, UnicodeError) as exc:
                raise DataError(f"Invalid JSON from official service {url}: {exc}") from exc
        raise DataError("Service request did not return data.")

    @staticmethod
    def validate_meta(meta, fields, geometry_type):
        actual = {f["name"] for f in meta.get("fields", [])}
        missing = set(fields) - actual
        sr = meta.get("extent", {}).get("spatialReference", {})
        if missing or meta.get("geometryType") != geometry_type:
            raise DataError(f"Official schema changed; missing fields {sorted(missing)}, "
                            f"geometry {meta.get('geometryType')}. Reverify field mappings.")
        if sr.get("latestWkid", sr.get("wkid")) != 3857:
            raise DataError(f"Source spatial reference changed: {sr}; reverify transformation.")

    def inspect(self):
        self.progress("Verifying official route and county service schemas...")
        self.route_meta = self.request(ROUTES)
        self.county_meta = self.request(COUNTIES)
        self.validate_meta(self.route_meta, ROUTE_FIELDS, "esriGeometryPolyline")
        self.validate_meta(self.county_meta, COUNTY_FIELDS, "esriGeometryPolygon")
        if not self.route_meta.get("hasM") or self.route_meta.get("hasZ"):
            raise DataError("Official Route Master no longer supplies supported XYM calibration.")
        service = self.request(ROUTES.rsplit("/", 1)[0])
        item = self.request("https://www.arcgis.com/sharing/rest/content/items/"
                            "f0fab44361e342298880d1d848a4e720")
        locality_item = self.request("https://www.arcgis.com/sharing/rest/content/items/"
                                    "d28169c81fd94122a858f47e6607d29b")
        self.source_info = {
            "portal": PORTAL, "route_url": ROUTES, "county_url": COUNTIES,
            "route_description": service.get("serviceDescription"),
            "route_item_modified": item.get("modified"),
            "county_item_modified": locality_item.get("modified"),
            "spatial_reference": self.route_meta["extent"]["spatialReference"],
            "measure_system": "OSM", "measure_units": "miles",
            "measure_authority": GUIDE, "accessed_utc": datetime.now(timezone.utc).isoformat(),
            "locate_method": "Interpolation between original calibrated XYM vertices; no length scaling",
            "endpoint_identity_tolerance_source_metres": XY_EPS,
        }

    def query_all(self, url, meta, **params):
        oid = next(f["name"] for f in meta["fields"] if f["type"] == "esriFieldTypeOID")
        id_params = {k: v for k, v in params.items()
                     if k not in ("outFields", "returnGeometry", "returnM")}
        result = self.request(url + "/query", **id_params, returnIdsOnly=True)
        if result.get("exceededTransferLimit"):
            raise DataError("Object-ID query was truncated; refusing incomplete route list.")
        ids = sorted(set(result.get("objectIds") or []))
        features = []
        size = min(meta.get("maxRecordCount", 1000), 250)

        def fetch(batch):
            check_cancel(self.cancel)
            attributes = {k: v for k, v in params.items() if k not in
                          ("where", "geometry", "geometryType", "inSR", "spatialRel")}
            data = self.request(url + "/query", **attributes, objectIds=",".join(map(str, batch)))
            found = data.get("features", [])
            actual = {f["attributes"][oid] for f in found}
            if data.get("exceededTransferLimit") or actual != set(batch):
                if len(batch) == 1:
                    raise DataError(f"Incomplete query for {url}, object {batch[0]}; "
                                    "data may have changed during this run.")
                mid = len(batch) // 2
                return fetch(batch[:mid]) + fetch(batch[mid:])
            if params.get("returnGeometry"):
                sr = data.get("spatialReference", {})
                if sr.get("latestWkid", sr.get("wkid")) != 3857:
                    raise DataError(f"Unexpected query spatial reference: {sr}.")
            return found

        for start in range(0, len(ids), size):
            self.progress(f"Retrieving official features {start + 1}-{min(start + size, len(ids))}"
                          f" of {len(ids)}...")
            features.extend(fetch(ids[start:start + size]))
        return features

    def counties(self):
        if self.county_meta is None:
            self.inspect()
        data = self.query_all(COUNTIES, self.county_meta, where="JURISTYPE='CO'",
                              outFields=",".join(COUNTY_FIELDS), returnGeometry=False)
        return sorted([f["attributes"] for f in data], key=lambda a: natural_key(a["NAME"]))

    def county_geometry(self, county):
        data = self.query_all(COUNTIES, self.county_meta,
                              where="OBJECTID=" + str(int(county["OBJECTID"])),
                              outFields="*", returnGeometry=True)
        if len(data) != 1:
            raise DataError("County selection no longer resolves to exactly one feature.")
        return data[0]["geometry"], polygon_from_esri(data[0]["geometry"]["rings"])

    def routes_in_county(self, county):
        geometry, _ = self.county_geometry(county)
        return self.query_all(ROUTES, self.route_meta, where="RTE_NBR IS NOT NULL",
                              geometry=geometry, geometryType="esriGeometryPolygon",
                              inSR=3857, spatialRel="esriSpatialRelIntersects",
                              outFields=",".join(ROUTE_FIELDS), returnGeometry=False)

    def prepare(self, county, route, begin=None, end=None):
        county_geometry, polygon = self.county_geometry(county)
        selected = self.query_all(ROUTES, self.route_meta,
                                 where="RTE_NM=" + sql_string(route["RTE_NM"]),
                                 outFields="*", returnGeometry=True, returnM=True)
        if len(selected) != 1:
            raise DataError("Route ID resolves to multiple/no records; selection is ambiguous.")
        attributes = selected[0]["attributes"]
        if attributes["RTE_MEASURE_SYSTEM_CD"] != "OSM":
            raise DataError(f"Route measure system is {attributes['RTE_MEASURE_SYSTEM_CD']}, "
                            "not verified Official State Mileage. Choose an OSM route.")
        direction, prime = attributes.get("RTE_DIRECTION_CD"), attributes.get("RTE_PRIME_DIRECTION_CD")
        if direction and prime and direction != prime:
            raise DataError(
                f"Route {attributes['RTE_NM']} is {direction}; its official prime direction is "
                f"{prime}. VDOT says non-prime-direction measures are not fully validated.\n"
                f"Select the {prime} prime-direction variant for this road. If it is not listed, "
                "obtain authoritative validation from VDOT for the selected route.\n"
                "No DGN edits have been made.")
        paths = parse_paths(selected[0]["geometry"])
        roads, intervals, issues = clipped_roads(paths, polygon, cancel=self.cancel)
        if not roads or not intervals:
            raise DataError("No calibrated route portion inside selected county. Obtain "
                            "VDOT calibrated LRS data; geometric distance is not official mileage.")
        lo = intervals[0][0] if begin is None else begin
        hi = intervals[-1][1] if end is None else end
        if lo > hi or not within_intervals(lo, intervals) or not within_intervals(hi, intervals):
            raise DataError(f"Beginning/end must lie in available county LRS intervals: {intervals}")
        if begin is not None or end is not None:
            roads, _, _ = clipped_roads(paths, polygon, lo, hi, self.cancel)
        self.progress("Locating original calibrated half-mile events, then filtering to county...")
        events, omissions = locate_events(paths, polygon, lo, hi, self.cancel)
        omissions.extend({"measure": None, "reason": s} for s in issues)
        if not events and half_miles(lo, hi):
            raise DataError("No usable authoritative half-mile calibration in selected portion. "
                            "Generation stopped; obtain valid VDOT LRS calibration.")
        sources = dict(self.source_info)
        sources["route_retrieved_utc"] = datetime.now(timezone.utc).isoformat()
        sources["route_currency_date"] = attributes.get("LRM_CURRENCY_DT")
        sources["county_last_update"] = county.get("LASTUPDATE")
        return Plan(county, attributes, roads, events, intervals, lo, hi, sources, omissions,
                    county_geometry["rings"])

LIBRARY = "VirginiaCountyLRS_v1"


ITEM = "GeneratedElement"


PROPERTIES = ("ToolId", "CountyId", "CountyName", "RouteId", "Measure", "Kind",
              "SourceJSON", "SourceVerticesJSON", "AnchorJSON", "RunId")


ROAD_LEVEL = "GIS_LRS_ROAD"


MARKER_LEVEL = "GIS_LRS_MILEPOST"


TICK_LEVEL = "GIS_LRS_MILEPOST_LEADER"
COUNTY_LEVEL = "GIS_LRS_MILEPOST_COUNTY"


REPROJECT_TOLERANCE_METRES = 0.05


def require_status(status, operation):
    if int(status) != 0:
        raise DataError(f"{operation} failed: {status}")


METRES_PER_FOOT = 0.3048


@dataclass(frozen=True)
class LineStyle:
    level: str
    color: str = "#282828"
    weight: int = 0

    def validate(self):
        if not self.level.strip() or self.level != self.level.strip():
            raise DataError("Line level names must be nonempty with no outer whitespace.")
        if not re.fullmatch(r"#[0-9a-fA-F]{6}", self.color):
            raise DataError("Line color must be a six-digit hex color, for example #FFFFFF.")
        if type(self.weight) is not int or not 0 <= self.weight <= 31:
            raise DataError("MicroStation line weight must be an integer from 0 to 31.")

    @property
    def rgb(self):
        return tuple(int(self.color[i:i + 2], 16) for i in (1, 3, 5))


@dataclass(frozen=True)
class MpStyle:
    width_feet: float = 10.0 / METRES_PER_FOOT
    offset_feet: float = 20.0 / METRES_PER_FOOT
    text_feet: float = 2.5 / METRES_PER_FOOT
    side: str = "Left"
    road_line: LineStyle = field(default_factory=lambda: LineStyle(ROAD_LEVEL, "#FF0000", 8))
    tick_line: LineStyle = field(default_factory=lambda: LineStyle(TICK_LEVEL, "#FFFFFF", 8))
    draw_county: bool = False
    county_line: LineStyle = field(default_factory=lambda: LineStyle(COUNTY_LEVEL, "#FFFF00", 5))
    label_coordinates: bool = False

    def validate(self):
        if not all(math.isfinite(v) for v in
                   (self.width_feet, self.offset_feet, self.text_feet)):
            raise DataError("Symbol controls must be finite numbers.")
        if self.width_feet <= 0 or self.offset_feet < 0 or self.text_feet <= 0:
            raise DataError("Symbol/text size must be positive; offset must be nonnegative.")
        if self.text_feet > self.width_feet / 3:
            raise DataError("Text height must be no more than one third of panel width.")
        if self.side not in ("Left", "Right"):
            raise DataError("Placement side must be Left or Right relative to increasing LRS M.")
        self.road_line.validate()
        self.tick_line.validate()
        self.county_line.validate()


@dataclass
class Prepared:
    plan: object
    elements: list
    previous: list
    context: tuple


class Native:
    def __init__(self):
        load_bentley()
        self.thread_id = threading.get_ident()
        self.model = ISessionMgr.GetActiveDgnModelRef()
        self.file = self.model.GetDgnFile()
        self.gcs = DgnGCS.FromModel(self.model, True)
        if self.gcs is None or not self.gcs.IsValid():
            raise DataError("Active model has no valid geographic coordinate system. "
                            "Assign a verified GCS in MicroStation, then reopen the Mileposts tab.")
        if self.file.IsReadOnly() or self.model.GetDgnModel().IsReadOnly():
            raise DataError("Active DGN/model is read-only.")
        self.info = self.model.GetModelInfo()
        self.scale = self.info.GetUorPerMeter()
        unit_status, master_factor = self.info.GetMasterUnit().GetConversionFactorFrom(
            self.info.GetStorageUnit())
        require_status(unit_status, "Checking model distance units")
        if not math.isfinite(self.scale) or self.scale <= 0 or master_factor <= 0:
            raise DataError("Model resolution or distance units are invalid.")
        self.source = BaseGCS.CreateGCS()
        status, warning, message = self.source.InitFromEPSGCode(3857)
        require_status(status, "Initializing verified source EPSG:3857")
        if warning or not self.source.IsValid():
            raise DataError(f"Source GCS initialization warning: {warning}: {message}")
        self.font = DgnFontManager.GetDefaultTrueTypeFont()
        if self.font is None:
            raise DataError("No supported TrueType font is available for milepost text.")
        self.colours = {}
        self.context = self.context_key()

    def assert_thread(self):
        if threading.get_ident() != self.thread_id:
            raise DataError("DGN APIs must run on the MicroStation application thread.")

    def context_key(self):
        active = ISessionMgr.GetActiveDgnModelRef()
        active_gcs = DgnGCS.FromModel(active, True)
        if active_gcs is None or not active_gcs.IsValid():
            raise DataError("Active model GCS was removed/invalidated; generation stopped.")
        fingerprint = []
        for xy in ((-8750000, 4550000), (-8749000, 4550000), (-8750000, 4551000)):
            status, cartesian = self.source.CartesianFromCartesian2D(DPoint2d(*xy), active_gcs)
            if status not in (ReprojectStatus.eREPROJECT_Success, ReprojectStatus.eREPROJECT_NoChange):
                raise DataError(f"Active model is incompatible with Virginia source coordinates: {status}")
            uor = DPoint2d()
            active_gcs.UorsFromCartesian2D(uor, cartesian)
            fingerprint.extend((uor.x, uor.y))
        return (str(active.GetDgnFile().GetFileName()), active.GetDgnModel().GetModelId(),
                active_gcs.GetName(), active_gcs.GetDatumName(),
                active.GetModelInfo().GetUorPerMeter(), tuple(fingerprint))

    def check_context(self):
        self.assert_thread()
        if self.context_key() != self.context:
            raise DataError("Active file/model/GCS/units changed; reselect the route on the Mileposts tab.")

    def transform(self, xy):
        self.assert_thread()
        status, cartesian = self.source.CartesianFromCartesian2D(DPoint2d(*xy), self.gcs)
        if status not in (ReprojectStatus.eREPROJECT_Success, ReprojectStatus.eREPROJECT_NoChange):
            raise DataError(f"Horizontal datum/GCS transformation failed at {xy}: {status}. "
                            "Check installed datum grids and coordinate-system compatibility.")
        result = DPoint2d()
        self.gcs.UorsFromCartesian2D(result, cartesian)
        if not all(math.isfinite(v) for v in (result.x, result.y)):
            raise DataError("Transformation returned nonfinite model coordinates.")
        return (result.x, result.y)

    def road_vertices(self, source_path):
        result = [self.transform(source_path[0][:2])]

        def segment(a, b, pa, pb, depth=0):
            midpoint = ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2)
            transformed = self.transform(midpoint)
            deviation = math.hypot(transformed[0] - (pa[0] + pb[0]) / 2,
                                   transformed[1] - (pa[1] + pb[1]) / 2) / self.scale
            if deviation > REPROJECT_TOLERANCE_METRES:
                if depth >= 20:
                    raise DataError("Road reprojection could not meet 0.05-metre chord tolerance.")
                return (segment(a, midpoint, pa, transformed, depth + 1) +
                        segment(midpoint, b, transformed, pb, depth + 1))
            return [pb]

        for a, b in zip(source_path, source_path[1:]):
            result.extend(segment(a[:2], b[:2], result[-1], self.transform(b[:2])))
        return result

    def colour(self, rgb):
        if rgb not in self.colours:
            value = DgnColorMap.CreateElementColor(IntColorDef(*rgb), None, None, self.file)
            if value == 0xFFFFFFFF:
                raise DataError(f"Could not create RGB colour {rgb}.")
            self.colours[rgb] = value
        return self.colours[rgb]

    def symbology(self, handle, rgb, weight=0):
        setter = ElementPropertiesSetter()
        setter.SetColor(self.colour(rgb))
        setter.SetWeight(weight)
        setter.SetLinestyle(0, None)
        setter.Apply(handle)

    def line(self, points, rgb=(40, 40, 40), weight=0):
        handle = EditElementHandle()
        require_status(LineStringHandler.CreateLineStringElement(
            handle, None, [DPoint3d(x, y, 0) for x, y in points],
            self.model.Is3d(), self.model), "Creating native line string")
        self.symbology(handle, rgb, weight)
        return handle

    def panel(self, points):
        handle = EditElementHandle()
        require_status(ShapeHandler.CreateShapeElement(
            handle, None, [DPoint3d(x, y, 0) for x, y in points],
            self.model.Is3d(), self.model), "Creating native rounded panel")
        self.symbology(handle, (255, 255, 255), 2)
        if not ShapeHandler.GetInstance().AddSolidFill(
                handle, self.colour((0, 100, 55)), True):
            raise DataError("Could not add native green panel fill.")
        return handle

    def text(self, value, xy, height):
        model = self.model.GetDgnModel()
        properties = TextBlockProperties.Create(model)
        properties.SetIsViewIndependent(False)
        paragraph = ParagraphProperties.Create(model)
        paragraph.SetJustification(TextElementJustification.eCenterMiddle)
        run = RunProperties.Create(self.font, DPoint2d(height * 0.8, height), model)
        block = TextBlock(properties, paragraph, run, model)
        block.AppendText(value)
        block.SetUserOrigin(DPoint3d(xy[0], xy[1], 0))
        rotation = RotMatrix()
        rotation.InitIdentity()
        block.SetOrientation(rotation)
        handle = EditElementHandle()
        status = TextElemHandler.CreateElement(handle, None, block)
        if status != TextBlockToElementResult.eTEXTBLOCK_TO_ELEMENT_RESULT_Success:
            raise DataError(f"Creating native text '{value}' failed: {status}")
        self.symbology(handle, (255, 255, 255))
        return handle

    def marker(self, event, style):
        anchor = self.transform(event.xy)
        dx, dy = event.tangent
        length = math.hypot(dx, dy)
        if not math.isfinite(length) or length <= 0:
            raise DataError("A valid route tangent is required for marker offset placement.")
        sample = self.transform((event.xy[0] + dx / length,
                                 event.xy[1] + dy / length))
        tx, ty = sample[0] - anchor[0], sample[1] - anchor[1]
        norm = math.hypot(tx, ty)
        if norm <= 0:
            raise DataError("Transformed route tangent is degenerate.")
        sign = 1 if style.side == "Left" else -1
        feet_to_uor = METRES_PER_FOOT * self.scale
        offset = style.offset_feet * feet_to_uor
        cx, cy = anchor[0] - sign * ty / norm * offset, anchor[1] + sign * tx / norm * offset
        width, text = style.width_feet * feet_to_uor, style.text_feet * feet_to_uor
        value = f"{event.measure:.1f}"
        whole, decimal = value.split(".")
        digits = list(whole)
        digit_gap = text * 0.25
        height = (len(digits) + 2.8) * text + (len(digits) - 1) * digit_gap
        left, right = cx - width / 2, cx + width / 2
        bottom, top = cy - height / 2, cy + height / 2
        radius = min(width * 0.12, text * 0.5)
        outline = []
        for x, y, start in ((right - radius, top - radius, 0),
                            (left + radius, top - radius, 90),
                            (left + radius, bottom + radius, 180),
                            (right - radius, bottom + radius, 270)):
            for step in range(13):
                angle = math.radians(start + step * 90 / 12)
                outline.append((x + radius * math.cos(angle), y + radius * math.sin(angle)))
        outline.append(outline[0])
        children = [self.panel(outline)]
        children.append(self.text("MILE", (cx, top - text * 0.65), text * 0.55))
        for index, digit in enumerate(digits):
            children.append(self.text(
                digit, (cx, top - text * 1.55 - index * (text + digit_gap)), text))
        divider_y = bottom + text * 1.25
        children.append(self.line([(left + radius, divider_y), (right - radius, divider_y)],
                                  (255, 255, 255), 1))
        children.append(self.text("." + decimal, (cx, bottom + text * 0.65), text * 0.8))
        cell = EditElementHandle()
        NormalCellHeaderHandler.CreateOrphanCellElement(
            cell, "VDOT_LRS_" + value, self.model.Is3d(), self.model)
        if not cell.IsValid():
            raise DataError("Could not create editable native annotation cell.")
        for child in children:
            require_status(NormalCellHeaderHandler.AddChildElement(cell, child), "Adding cell child")
        require_status(NormalCellHeaderHandler.AddChildComplete(cell), "Finalizing annotation cell")
        require_status(NormalCellHeaderHandler.SetDescription(
            cell, f"LRS reference annotation {value}; not an existing roadside sign"), "Cell description")
        # The anchor/tick is a separate element and never moves with the displayed cell.
        vx, vy = cx - anchor[0], cy - anchor[1]
        if vx or vy:
            fraction = min(width / 2 / abs(vx) if vx else math.inf,
                           height / 2 / abs(vy) if vy else math.inf, 1.0)
            edge = (cx - vx * fraction, cy - vy * fraction)
        else:
            edge = anchor
        if edge != anchor:
            tick = self.line([anchor, edge], style.tick_line.rgb, style.tick_line.weight)
        else:
            size = text * 0.2
            tick = self.line([(anchor[0] - size, anchor[1]), (anchor[0] + size, anchor[1])],
                             style.tick_line.rgb, style.tick_line.weight)
        return cell, tick, {"source_xy": event.xy, "model_uor": anchor,
                            "display_centre_uor": (cx, cy)}

    def existing(self, county_id, route_id):
        self.assert_thread()
        found = []
        if ItemTypeLibrary.FindByName(LIBRARY, self.file) is None:
            return found
        for ref in self.model.GetDgnModel().GetGraphicElements():
            handle = ElementHandle(ref, self.model)
            host = CustomItemHost(handle)
            instance = host.GetCustomItem(LIBRARY, ITEM)
            if instance is None:
                continue
            values = {}
            for name in ("ToolId", "CountyId", "RouteId"):
                value = ECValue()
                require_status(instance.GetValue(value, name), "Reading ownership metadata")
                values[name] = value.GetString()
            if (values["ToolId"] == TOOL_ID and values["CountyId"] == county_id and
                    values["RouteId"] == route_id):
                found.append(ref)
        return found

    def coordinate_label(self, event, style, anchor):
        description = self.gcs.GetDescription()
        if not ("Virginia State Plane" in description and "US Foot" in description):
            raise DataError(
                "Coordinate labels require a Virginia State Plane GCS in US survey feet. "
                "Assign the correct State Plane zone to the active model, or uncheck "
                "the coordinate-label option. No coordinate system is assumed.")
        if not hasattr(self, "wgs84"):
            self.wgs84 = BaseGCS.CreateGCS()
            status, _, message = self.wgs84.InitFromEPSGCode(4326)
            require_status(status, f"Initializing WGS84 geographic coordinates: {message}")
        status, lonlat = self.source.CartesianFromCartesian2D(DPoint2d(*event.xy), self.wgs84)
        require_status(status, "Converting the LRS anchor to WGS84 latitude/longitude")
        status, state = self.source.CartesianFromCartesian2D(DPoint2d(*event.xy), self.gcs)
        require_status(status, "Converting the LRS anchor to State Plane coordinates")
        if not all(math.isfinite(v) for v in (lonlat.x, lonlat.y, state.x, state.y)):
            raise DataError("Coordinate labels received nonfinite transformed values.")
        lines = [
            "WGS84 (decimal degrees)",
            f"Lat: {lonlat.y:.3f}   Lon: {lonlat.x:.3f}",
            f"State Plane: {self.gcs.GetName()} / {self.gcs.GetDatumName()} (ftUS)",
            f"E: {state.x:.3f}",
            f"N: {state.y:.3f}",
        ]
        size = style.text_feet * METRES_PER_FOOT * self.scale * 0.4
        cx, cy = anchor["display_centre_uor"]
        x = cx + style.width_feet * METRES_PER_FOOT * self.scale / 2 + size * (
            1 + max(map(len, lines)) * 0.65 / 2)
        cell = EditElementHandle()
        NormalCellHeaderHandler.CreateOrphanCellElement(
            cell, f"VDOT_COORD_{event.measure:.1f}", self.model.Is3d(), self.model)
        if not cell.IsValid():
            raise DataError("Could not create the editable coordinate label cell.")
        for index, line in enumerate(lines):
            child = self.text(line, (x, cy + (2 - index) * size * 1.4), size)
            require_status(NormalCellHeaderHandler.AddChildElement(cell, child),
                           "Adding coordinate label text")
        require_status(NormalCellHeaderHandler.AddChildComplete(cell),
                       "Finalizing coordinate label cell")
        require_status(NormalCellHeaderHandler.SetDescription(
            cell, f"Coordinates of LRS anchor {event.measure:.1f}; not offset sign position"),
            "Coordinate label description")
        metadata = dict(anchor, longitude_wgs84=lonlat.x, latitude_wgs84=lonlat.y,
                        state_plane_easting=state.x, state_plane_northing=state.y,
                        state_plane_gcs=self.gcs.GetName(), state_plane_datum=self.gcs.GetDatumName(),
                        state_plane_units="US survey feet")
        return cell, metadata

    def prepare(self, plan, style, cancel=None, progress=None):
        self.check_context()
        style.validate()
        progress = progress or (lambda message: None)
        elements = []
        if style.draw_county:
            if not plan.county_rings:
                raise DataError("Authoritative county boundary geometry is missing; generation stopped.")
            for index, ring in enumerate(plan.county_rings):
                check_cancel(cancel)
                progress(f"Preparing native county boundary {index + 1}/{len(plan.county_rings)}...")
                elements.append((self.line(self.road_vertices(ring), style.county_line.rgb,
                                           style.county_line.weight),
                                 style.county_line.level, "CountyBoundary", "", ring, {}))
        for index, road in enumerate(plan.roads):
            check_cancel(cancel)
            progress(f"Preparing native road {index + 1}/{len(plan.roads)}...")
            elements.append((self.line(self.road_vertices(road), style.road_line.rgb,
                                       style.road_line.weight),
                             style.road_line.level, "Road", "", road, {}))
        for index, event in enumerate(plan.events):
            check_cancel(cancel)
            progress(f"Preparing native annotation {index + 1}/{len(plan.events)}...")
            cell, tick, anchor = self.marker(event, style)
            value = f"{event.measure:.1f}"
            elements.append((cell, MARKER_LEVEL, "Marker", value, [], anchor))
            elements.append((tick, style.tick_line.level, "Tick", value, [], anchor))
            if style.label_coordinates:
                coordinates, metadata = self.coordinate_label(event, style, anchor)
                elements.append((coordinates, "GIS_LRS_COORDINATES", "Coordinates",
                                 value, [], metadata))
        progress("Checking active model after native preparation...")
        self.check_context()
        progress("Inspecting previous tool-owned output...")
        previous = self.existing(plan.county["GEOID"], plan.route["RTE_NM"])
        return Prepared(plan, elements, previous, self.context)

    def item_type(self):
        library = ItemTypeLibrary.FindByName(LIBRARY, self.file)
        if library is None:
            library = ItemTypeLibrary(LIBRARY, self.file, False)
            item = library.AddItemType(ITEM, False)
            if item is None:
                raise DataError("Could not create tool ownership Item Type.")
            for name in PROPERTIES:
                prop = item.AddProperty(name, False)
                if prop is None or not prop.SetType(CustomProperty.Type1.eString):
                    raise DataError(f"Could not define ownership property {name}.")
            if not library.Write():
                raise DataError("Could not persist tool Item Type Library.")
        item = library.GetItemTypeByName(ITEM)
        if item is None:
            raise DataError("Existing tool Item Type Library has an incompatible schema.")
        for name in PROPERTIES:
            prop = item.GetPropertyByName(name)
            if prop is None or prop.GetType() != CustomProperty.Type1.eString:
                raise DataError(f"Existing ownership property {name} is incompatible.")
        self.ownership_library = library
        return item

    def levels(self, names):
        cache = self.file.GetLevelCache()
        result = {}
        for name in dict.fromkeys(names):
            handle = cache.GetLevelByName(name)
            if not handle.IsValid():
                handle = cache.CreateLevel(name, LEVEL_NULL_CODE, LEVEL_NULL_ID)
            if not handle.IsValid():
                raise DataError(f"Could not create level {name}: {handle.GetStatus()}")
            result[name] = handle.GetLevelId()
        require_status(cache.Write(), "Saving dedicated GIS levels")
        return result

    def commit(self, prepared, replace_authorized=False, progress=None):
        progress = progress or (lambda text: None)
        self.check_context()
        if prepared.context != self.context:
            raise DataError("Prepared geometry belongs to a different DGN model.")
        if prepared.previous and not replace_authorized:
            raise DataError("Replacement requires explicit user confirmation.")
        current = self.existing(prepared.plan.county["GEOID"], prepared.plan.route["RTE_NM"])
        if {r.GetElementId() for r in current} != {r.GetElementId() for r in prepared.previous}:
            raise DataError("Tool-owned output changed while preparing; regenerate for a fresh confirmation.")
        manager = ITxnManager.GetManager()
        if not manager.IsActive() or not self.file.IsTransactable():
            raise DataError("Undo journaling is not active; enable a transactable DGN before generation.")
        position = manager.GetCurrTxnPos()
        manager.StartTxnGroup(True)
        added = []
        try:
            progress("Creating/checking tool Item Type Library")
            item = self.item_type()
            progress("Creating/checking dedicated GIS levels")
            levels = self.levels([element[1] for element in prepared.elements])
            plan = prepared.plan
            source = dict(plan.sources, dgn_gcs=self.gcs.GetName(),
                          dgn_datum=self.gcs.GetDatumName(), dgn_uor_per_metre=self.scale,
                          road_reprojection_chord_tolerance_metres=REPROJECT_TOLERANCE_METRES)
            run_id = source["route_retrieved_utc"]
            for handle, level, kind, measure, vertices, anchor in prepared.elements:
                progress(f"Adding {kind} {measure} and ownership metadata")
                setter = ElementPropertiesSetter()
                setter.SetLevel(levels[level])
                setter.Apply(handle)
                progress(f"Adding {kind} {measure} to model")
                require_status(handle.AddToModel(), "Adding prepared native element")
                added.append(handle.GetElementId())
                progress(f"Creating metadata host for element {handle.GetElementId()}")
                host = CustomItemHost(handle, False)
                progress(f"Applying ownership Item Type to element {handle.GetElementId()}")
                instance = host.ApplyCustomItem(item)
                if instance is None:
                    raise DataError("Could not attach persistent ownership metadata.")
                values = {
                    "ToolId": TOOL_ID, "CountyId": plan.county["GEOID"],
                    "CountyName": plan.county["NAMELSAD"], "RouteId": plan.route["RTE_NM"],
                    "Measure": measure, "Kind": kind, "RunId": run_id,
                    "SourceJSON": json.dumps(source, allow_nan=False),
                    "SourceVerticesJSON": json.dumps(vertices, allow_nan=False),
                    "AnchorJSON": json.dumps(anchor, allow_nan=False),
                }
                for name, value in values.items():
                    progress(f"Writing {name} on element {handle.GetElementId()}")
                    require_status(instance.SetValue(name, ECValue(value)), f"Writing {name}")
                progress(f"Persisting metadata on element {handle.GetElementId()}")
                require_status(instance.WriteChanges(), "Saving generated-element metadata")
            # Old output stays intact until every new element and ownership record exists.
            for ref in current:
                require_status(EditElementHandle(ref, self.model).DeleteFromModel(),
                               "Replacing previous tool-owned element")
            actual = self.existing(plan.county["GEOID"], plan.route["RTE_NM"])
            if {r.GetElementId() for r in actual} != set(added):
                raise DataError("Post-generation ownership verification failed; refusing duplicate output.")
            manager.EndTxnGroup()
        except Exception as exc:
            manager.EndTxnGroup()
            rollback = manager.CancelToPos(position, False)
            if int(rollback) != 0:
                raise DataError(f"Generation failed: {exc}. ROLLBACK FAILED ({rollback}); "
                                f"partial output may remain, added IDs: {added}. Do not assume success.") from exc
            raise DataError(f"Generation failed and element changes were rolled back: {exc}. "
                            "New tool levels/Item Type definitions may remain.") from exc
        progress("Saving verified native elements to the DGN")
        save_status = self.file.ProcessChanges(DgnSaveReason.eUserInitiated)
        if int(save_status) != 0:
            raise DataError(f"Native elements exist in memory but DGN persistence failed: {save_status}. "
                            "Save/inspect the DGN; generation is NOT reported as complete.")
        return {"road_elements": len(prepared.plan.roads),
                "county_boundary_elements": sum(element[2] == "CountyBoundary"
                                                for element in prepared.elements),
                "coordinate_labels": sum(element[2] == "Coordinates"
                                         for element in prepared.elements),
                "markers": len(prepared.plan.events), "tick_elements": len(prepared.plan.events),
                "replaced_elements": len(current), "omissions": prepared.plan.omissions,
                "skipped_measure_count": len({o["measure"] for o in prepared.plan.omissions
                    if o["measure"] is not None and "retained separately" not in o["reason"]}),
                "element_ids": added}


# --------------------------------------------------------------------------- #
# UI widgets
# --------------------------------------------------------------------------- #
def paint_sign(p, rect, speed, is_end=False):
    """Paint an R2-1 style sign into rect using QPainter."""
    p.save()
    p.setRenderHint(QtGui.QPainter.Antialiasing)
    r = QtCore.QRectF(rect)
    w = r.width()
    p.setPen(QtGui.QPen(QtGui.QColor("#000"), max(1.0, w * 0.02)))
    p.setBrush(QtGui.QColor("#fff"))
    p.drawRoundedRect(r, w * 0.08, w * 0.08)
    inner = r.adjusted(w * 0.06, w * 0.06, -w * 0.06, -w * 0.06)
    p.setPen(QtGui.QPen(QtGui.QColor("#000"), max(1.0, w * 0.035)))
    p.setBrush(Qt.NoBrush)
    p.drawRoundedRect(inner, w * 0.05, w * 0.05)
    h = r.height()

    def txt(s, y0, y1, size_frac, color="#000"):
        f = QtGui.QFont("Arial", 1)
        f.setBold(True)
        f.setPixelSize(max(4, int(h * size_frac)))
        p.setFont(f)
        p.setPen(QtGui.QColor(color))
        p.drawText(QtCore.QRectF(r.left(), r.top() + h * y0, w, h * (y1 - y0)), Qt.AlignCenter, s)

    num = str(speed) if speed else "--"
    if is_end:
        band = QtCore.QRectF(r.left() + w * 0.12, r.top() + h * 0.10, w * 0.76, h * 0.18)
        p.setPen(Qt.NoPen)
        p.setBrush(QtGui.QColor("#000"))
        p.drawRect(band)
        txt("END", 0.10, 0.28, 0.13, "#fff")
        txt("SPEED LIMIT", 0.30, 0.42, 0.085)
        txt(num, 0.42, 0.92, 0.38)
    else:
        txt("SPEED", 0.08, 0.28, 0.15)
        txt("LIMIT", 0.27, 0.47, 0.15)
        txt(num, 0.45, 0.93, 0.40)
    p.restore()


class SignPreview(QtWidgets.QWidget):
    def __init__(self, speed=55, is_end=False, size=(56, 70), parent=None):
        super().__init__(parent)
        self.speed, self.is_end = speed, is_end
        self.setFixedSize(*size)

    def set_speed(self, s):
        self.speed = s
        self.update()

    def paintEvent(self, _):
        p = QtGui.QPainter(self)
        paint_sign(p, self.rect().adjusted(1, 1, -1, -1), self.speed, self.is_end)
        p.end()


class SpeedBadgeDelegate(QtWidgets.QStyledItemDelegate):
    def paint(self, painter, option, index):
        if option.state & QtWidgets.QStyle.State_Selected:
            painter.fillRect(option.rect, sel_color())
        speed = index.data(Qt.DisplayRole)
        h = option.rect.height() - 6
        w = int(h / SIGN_ASPECT)
        x = option.rect.left() + 8
        paint_sign(painter, QtCore.QRect(x, option.rect.top() + 3, w, h), speed)
        rgb = speed_rgb(speed or 0)
        painter.save()
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QtGui.QColor(*rgb))
        painter.drawRoundedRect(QtCore.QRectF(x + w + 8, option.rect.center().y() - 3, 18, 6), 3, 3)
        painter.restore()

    def sizeHint(self, option, index):
        return QtCore.QSize(70, 40)


class Card(QtWidgets.QFrame):
    def __init__(self, step, title, parent=None):
        super().__init__(parent)
        self.setObjectName("card")
        lay = QtWidgets.QVBoxLayout(self)
        lay.setContentsMargins(16, 14, 16, 16)
        lay.setSpacing(10)
        head = QtWidgets.QHBoxLayout()
        if step is not None:
            badge = QtWidgets.QLabel(str(step))
            badge.setObjectName("stepBadge")
            badge.setAlignment(Qt.AlignCenter)
            badge.setFixedSize(22, 22)
            head.addWidget(badge)
        t = QtWidgets.QLabel(title)
        t.setObjectName("cardTitle")
        head.addWidget(t)
        head.addStretch(1)
        lay.addLayout(head)
        self.body = lay


class Chip(QtWidgets.QPushButton):
    def __init__(self, text, checked=True, parent=None):
        super().__init__(text, parent)
        self.setCheckable(True)
        self.setChecked(checked)
        self.setObjectName("chip")
        self.setCursor(Qt.PointingHandCursor)


class Toggle(QtWidgets.QCheckBox):
    """iOS-style switch drawn with QPainter."""

    def __init__(self, text, checked=True, parent=None):
        super().__init__(text, parent)
        self.setChecked(checked)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(24)

    def hitButton(self, pos):
        return self.contentsRect().contains(pos)

    def paintEvent(self, _):
        p = QtGui.QPainter(self)
        p.setRenderHint(QtGui.QPainter.Antialiasing)
        track = QtCore.QRectF(0, (self.height() - 18) / 2, 34, 18)
        p.setPen(Qt.NoPen)
        p.setBrush(QtGui.QColor(C_ACCENT if self.isChecked() else THEME["knob_off"]))
        p.drawRoundedRect(track, 9, 9)
        knob_x = track.right() - 16 if self.isChecked() else track.left() + 2
        p.setBrush(QtGui.QColor("#ffffff"))
        p.drawEllipse(QtCore.QRectF(knob_x, track.top() + 2, 14, 14))
        p.setPen(QtGui.QColor(C_TEXT if self.isEnabled() else C_MUTED))
        p.drawText(QtCore.QRectF(44, 0, self.width() - 44, self.height()), Qt.AlignVCenter | Qt.AlignLeft,
                   self.text())
        p.end()

    def sizeHint(self):
        fm = self.fontMetrics()
        return QtCore.QSize(48 + fm.horizontalAdvance(self.text()), 24)


STYLE = """
* {{ font-family: 'Segoe UI'; font-size: 10pt; color: {text}; }}
QMainWindow, #root {{ background: {bg}; }}
#card {{ background: {card}; border: 1px solid {border}; border-radius: 12px; }}
#cardTitle {{ font-size: 11pt; font-weight: 600; }}
#stepBadge {{ background: {accent}; color: white; border-radius: 11px; font-weight: 700; font-size: 9pt; }}
#title {{ font-size: 17pt; font-weight: 700; }}
#subtitle, #muted {{ color: {muted}; }}
#pill {{ border-radius: 10px; padding: 3px 10px; font-size: 9pt; font-weight: 600; }}
#stat {{ background: {cardhi}; border: 1px solid {border}; border-radius: 10px; }}
#statValue {{ font-size: 13pt; font-weight: 700; }}
#statLabel {{ color: {muted}; font-size: 8.5pt; }}
QLineEdit, QPlainTextEdit, QSpinBox, QDoubleSpinBox, QComboBox {{
    background: {bg}; border: 1px solid {border}; border-radius: 8px; padding: 6px 8px;
    selection-background-color: {accent}; }}
QLineEdit:focus, QSpinBox:focus, QDoubleSpinBox:focus, QComboBox:focus {{ border: 1px solid {accent}; }}
QComboBox::drop-down {{ border: none; width: 20px; }}
QComboBox QAbstractItemView {{ background: {card}; border: 1px solid {border}; selection-background-color: {accent}; }}
QSpinBox::up-button, QSpinBox::down-button, QDoubleSpinBox::up-button, QDoubleSpinBox::down-button {{ width: 0; }}
QRadioButton {{ spacing: 8px; }}
QRadioButton::indicator {{ width: 12px; height: 12px; border-radius: 8px; border: 2px solid {muted}; }}
QRadioButton::indicator:checked {{ border: 2px solid {accent}; background: qradialgradient(cx:0.5, cy:0.5, radius:0.5,
    fx:0.5, fy:0.5, stop:0 white, stop:0.55 white, stop:0.6 {accent}, stop:1 {accent}); }}
QPushButton {{ background: {cardhi}; border: 1px solid {border}; border-radius: 8px; padding: 8px 14px; font-weight: 600; }}
QPushButton:hover {{ border-color: {accent}; }}
QPushButton:disabled {{ color: {muted}; background: {card}; }}
QPushButton#primary {{ background: {accent}; border: none; color: white; }}
QPushButton#primary:hover {{ background: {prim_hover}; }}
QPushButton#primary:disabled {{ background: {prim_dis}; color: {prim_dis_text}; }}
QPushButton#danger {{ color: {err}; }}
QPushButton#chip {{ border-radius: 14px; padding: 4px 12px; font-weight: 500; background: {bg}; color: {muted}; }}
QPushButton#chip:checked {{ background: {chip_on}; border-color: {accent}; color: {text}; }}
QTableWidget {{ background: {card}; border: none; gridline-color: transparent; alternate-background-color: {alt};
    selection-background-color: {sel}; selection-color: {text}; }}
QTableWidget::item {{ padding: 4px 8px; border-bottom: 1px solid {border}; }}
QHeaderView::section {{ background: {card}; color: {muted}; border: none; border-bottom: 1px solid {border};
    padding: 8px; font-weight: 600; font-size: 9pt; }}
QProgressBar {{ background: {bg}; border: none; border-radius: 3px; height: 6px; }}
QProgressBar::chunk {{ background: {accent}; border-radius: 3px; }}
QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: {scroll}; border-radius: 4px; min-height: 30px; }}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: none; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: {scroll}; border-radius: 4px; min-width: 30px; }}
QAbstractScrollArea::corner {{ background: transparent; }}
QToolTip {{ background: {cardhi}; color: {text}; border: 1px solid {border}; padding: 6px; }}
QTabWidget::pane {{ border: none; }}
QTabBar::tab {{ background: transparent; color: {muted}; padding: 8px 16px; margin-right: 4px;
    border: none; border-bottom: 2px solid transparent; }}
QTabBar::tab:selected {{ color: {text}; border-bottom: 2px solid {accent}; }}
QTabBar::tab:hover {{ color: {text}; }}
QScrollArea, #leftCol, #leftViewport {{ background: transparent; border: none; }}
QPushButton#seg {{ border-radius: 0; padding: 6px 10px; font-weight: 500; background: {bg}; color: {muted}; }}
QPushButton#seg:checked {{ background: {seg_on}; border-color: {accent}; color: {text}; }}
QPushButton#segL {{ border-top-right-radius: 0; border-bottom-right-radius: 0; padding: 6px 10px; font-weight: 500;
    background: {bg}; color: {muted}; }}
QPushButton#segR {{ border-top-left-radius: 0; border-bottom-left-radius: 0; padding: 6px 10px; font-weight: 500;
    background: {bg}; color: {muted}; }}
QPushButton#segL:checked, QPushButton#segR:checked {{ background: {seg_on}; border-color: {accent};
    color: {text}; }}
QTableWidget::indicator {{ width: 14px; height: 14px; border-radius: 4px; border: 2px solid {muted}; }}
QTableWidget::indicator:checked {{ background: {accent}; border-color: {accent}; }}
"""


def theme_style(name):
    """Qt stylesheet for a theme; also switches the module colour constants."""
    return STYLE.format(**set_palette(name))


def vdot_logo_pixmap():
    import base64
    pm = QtGui.QPixmap()
    pm.loadFromData(base64.b64decode("".join(VDOT_LOGO_PNG)), "PNG")
    return pm


def swatch_icon(rgb, dashed=False, w=28, h=14):
    pm = QtGui.QPixmap(w, h)
    pm.fill(Qt.transparent)
    p = QtGui.QPainter(pm)
    p.setRenderHint(QtGui.QPainter.Antialiasing)
    pen = QtGui.QPen(QtGui.QColor(*rgb), 5, Qt.DashLine if dashed else Qt.SolidLine, Qt.RoundCap)
    p.setPen(pen)
    p.drawLine(3, h // 2, w - 3, h // 2)
    p.end()
    return QtGui.QIcon(pm)


class ShareBarDelegate(QtWidgets.QStyledItemDelegate):
    """Draws a share-of-miles bar in the class colour."""

    def paint(self, painter, option, index):
        frac = index.data(Qt.UserRole) or 0.0
        rgb = index.data(Qt.UserRole + 1) or (120, 120, 120)
        r = option.rect.adjusted(8, 0, -58, 0)
        bar = QtCore.QRectF(r.left(), r.center().y() - 4, r.width(), 8)
        painter.save()
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QtGui.QColor(THEME["knob_off"]))
        painter.drawRoundedRect(bar, 4, 4)
        painter.setBrush(QtGui.QColor(*rgb))
        painter.drawRoundedRect(QtCore.QRectF(bar.left(), bar.top(), max(4.0, bar.width() * frac), 8), 4, 4)
        painter.setPen(QtGui.QColor(C_TEXT))
        painter.drawText(QtCore.QRect(r.right() + 6, option.rect.top(), 50, option.rect.height()),
                         Qt.AlignVCenter | Qt.AlignRight, "%.1f %%" % (frac * 100))
        painter.restore()


class AdtBadgeDelegate(QtWidgets.QStyledItemDelegate):
    """ADT value in a pill coloured by its volume class."""

    def paint(self, painter, option, index):
        if option.state & QtWidgets.QStyle.State_Selected:
            painter.fillRect(option.rect, sel_color())
        adt = index.data(Qt.DisplayRole) or 0
        rgb = vol_info(vol_class(adt))[1]
        ph = option.fontMetrics.height() + 4
        r = QtCore.QRectF(option.rect.left() + 6, option.rect.center().y() - ph / 2.0, option.rect.width() - 12, ph)
        painter.save()
        painter.setRenderHint(QtGui.QPainter.Antialiasing)
        painter.setPen(Qt.NoPen)
        painter.setBrush(QtGui.QColor(*rgb))
        painter.drawRoundedRect(r, ph / 2.0, ph / 2.0)
        lum = 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]
        painter.setPen(QtGui.QColor("#111" if lum > 150 else "#fff"))
        f = painter.font()
        f.setBold(True)
        painter.setFont(f)
        painter.drawText(r, Qt.AlignCenter, "{:,}".format(adt) if adt else "—")
        painter.restore()


class KeyItem(QtWidgets.QTableWidgetItem):
    """Table item that sorts by a tuple stored in UserRole + 2 (route, milepost)."""

    def __lt__(self, other):
        a, b = self.data(Qt.UserRole + 2), other.data(Qt.UserRole + 2)
        if a is not None and b is not None:
            return a < b
        return super().__lt__(other)


def stat_row(items):
    """Row of stat tiles -> (layout, {key: value_label})."""
    lay = QtWidgets.QHBoxLayout()
    lay.setSpacing(10)
    out = {}
    for key, label in items:
        f = QtWidgets.QFrame()
        f.setObjectName("stat")
        fl = QtWidgets.QVBoxLayout(f)
        fl.setContentsMargins(10, 5, 10, 5)
        fl.setSpacing(0)
        v = QtWidgets.QLabel("—")
        v.setObjectName("statValue")
        l = QtWidgets.QLabel(label)
        l.setObjectName("statLabel")
        fl.addWidget(v)
        fl.addWidget(l)
        out[key] = v
        lay.addWidget(f, 1)
    return lay, out


def muted(text):
    l = QtWidgets.QLabel(text)
    l.setObjectName("muted")
    return l


def make_table(cols):
    t = QtWidgets.QTableWidget(0, len(cols))
    t.setHorizontalHeaderLabels(cols)
    t.verticalHeader().setVisible(False)
    t.setAlternatingRowColors(True)
    t.setShowGrid(False)
    t.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)
    t.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
    hh = t.horizontalHeader()
    hh.setHighlightSections(False)
    hh.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    return t


# --------------------------------------------------------------------------- #
# Main window
# --------------------------------------------------------------------------- #
class SpeedLimitWindow(QtWidgets.QMainWindow):
    COLS = ["Speed", "Route", "Type", "From", "To", "Miles", "Direction"]
    FC_COLS = ["Functional class", "Segments", "Miles", "Share of miles"]
    VOL_COLS = ["Route", "From MP", "To MP", "Miles", "ADT", "AAWDT", "Truck %", "K %", "Begins at", "Ends at"]
    mp_progress = QtCore.pyqtSignal(str)

    def __init__(self):
        super().__init__()
        self.setWindowTitle("VDOT Speed Limits, Functional Class, Traffic Volume & Mileposts  -  "
                            "Created by %s  (Build %s)" % (AUTHOR, BUILD_DATE))
        logo = vdot_logo_pixmap()
        if not logo.isNull():
            icon = QtGui.QPixmap(logo.width(), logo.width())
            icon.fill(Qt.white)
            p = QtGui.QPainter(icon)
            p.drawPixmap(0, (logo.width() - logo.height()) // 2, logo)
            p.end()
            self.setWindowIcon(QtGui.QIcon(icon))
        self.setWindowFlags(self.windowFlags() | Qt.WindowStaysOnTopHint)
        self.resize(1160, 740)
        self.settings = QtCore.QSettings("VDOT", "SpeedLimits")
        theme = str(self.settings.value("theme", "dark"))
        self.theme_name = theme if theme in THEMES else "dark"
        self._status_color = None
        self.setStyleSheet(theme_style(self.theme_name))
        self.features = []
        self.fc_features = []
        self.vol_features = []
        self.vol_year = VOL_SOURCES[0][0]
        self.fc_unchecked = set()
        self._fc_note = ""
        self.worker = None
        self.lookups = set()
        self.juris_codes = {}
        self.route_token = 0
        self.last_plot_ids = []
        self.dgn = Dgn()
        self._build()
        self._refresh_gcs()
        self._auto_size()
        self._mode_changed()
        self._populate_fc()
        self._load_counties()

    # ------------------------------------------------------------------ UI
    def _build(self):
        root = QtWidgets.QWidget()
        root.setObjectName("root")
        self.setCentralWidget(root)
        outer = QtWidgets.QVBoxLayout(root)
        outer.setContentsMargins(20, 16, 20, 14)
        outer.setSpacing(14)

        # Header
        head = QtWidgets.QHBoxLayout()
        titles = QtWidgets.QVBoxLayout()
        titles.setSpacing(0)
        trow = QtWidgets.QHBoxLayout()
        trow.setSpacing(10)
        logo = vdot_logo_pixmap()
        if not logo.isNull():
            badge = QtWidgets.QLabel()
            badge.setPixmap(logo.scaledToHeight(26, Qt.SmoothTransformation))
            badge.setToolTip("Virginia Department of Transportation")
            # White badge keeps the navy logo legible in dark mode
            badge.setStyleSheet("background:#ffffff; border-radius:6px; padding:3px 8px;")
            trow.addWidget(badge, 0, Qt.AlignVCenter)
        t = QtWidgets.QLabel("Speed Limits, Functional Class, Traffic Volume & Mileposts")
        t.setObjectName("title")
        trow.addWidget(t)
        trow.addStretch(1)
        st = QtWidgets.QLabel("Data from Virginia DOT  ·  speed zones plotted as MUTCD R2-1 signs  ·  "
                              "Created by %s  ·  Build %s" % (AUTHOR, BUILD_DATE))
        st.setObjectName("subtitle")
        titles.addLayout(trow)
        titles.addWidget(st)
        head.addLayout(titles)
        head.addStretch(1)
        self.gcs_pill = QtWidgets.QLabel()
        self.gcs_pill.setObjectName("pill")
        head.addWidget(self.gcs_pill)
        self.gcs_btn = QtWidgets.QPushButton("Assign GCS…")
        self.gcs_btn.clicked.connect(self._assign_gcs)
        head.addWidget(self.gcs_btn)
        self.theme_btn = QtWidgets.QPushButton()
        self.theme_btn.setCursor(Qt.PointingHandCursor)
        self.theme_btn.clicked.connect(self._toggle_theme)
        head.addWidget(self.theme_btn)
        self._theme_btn_text()
        outer.addLayout(head)

        body = QtWidgets.QHBoxLayout()
        body.setSpacing(14)
        outer.addLayout(body, 1)

        # Left column (scrolls on small screens)
        left_w = QtWidgets.QWidget()
        left_w.setObjectName("leftCol")
        left = QtWidgets.QVBoxLayout(left_w)
        left.setContentsMargins(0, 0, 6, 0)
        left.setSpacing(14)
        scroll = QtWidgets.QScrollArea()
        scroll.setWidget(left_w)
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.viewport().setObjectName("leftViewport")
        body.addWidget(scroll)

        left.addWidget(self._build_search_card())
        left.addStretch(1)
        # Size to content so nothing is clipped at higher display scaling.
        scroll.setFixedWidth(max(392, left_w.minimumSizeHint().width() + 14))

        # Right column - results
        right = QtWidgets.QFrame()
        right.setObjectName("card")
        rl = QtWidgets.QVBoxLayout(right)
        rl.setContentsMargins(12, 10, 12, 10)
        rl.setSpacing(6)
        body.addWidget(right, 1)

        rh = QtWidgets.QHBoxLayout()
        badge = QtWidgets.QLabel("2")
        badge.setObjectName("stepBadge")
        badge.setAlignment(Qt.AlignCenter)
        badge.setFixedSize(22, 22)
        rt = QtWidgets.QLabel("Review & plot")
        rt.setObjectName("cardTitle")
        rh.addWidget(badge)
        rh.addWidget(rt)
        rh.addStretch(1)
        self.undo_btn = QtWidgets.QPushButton("Remove last plot")
        self.undo_btn.setObjectName("danger")
        self.undo_btn.setEnabled(False)
        self.undo_btn.clicked.connect(self._remove_last)
        rh.addWidget(self.undo_btn)
        rl.addLayout(rh)

        self.tabs = QtWidgets.QTabWidget()
        self.tabs.setDocumentMode(True)
        tab_font = self.tabs.tabBar().font()
        tab_font.setBold(True)
        self.tabs.tabBar().setFont(tab_font)
        self.tabs.tabBar().setExpanding(False)
        self.tabs.addTab(self._build_speed_tab(), "Speed limits")
        self.tabs.addTab(self._build_fc_tab(), "Functional classification")
        self.tabs.addTab(self._build_vol_tab(), "Traffic volume")
        self.mp_tab = self._build_mp_tab()
        self.tabs.addTab(self.mp_tab, "Mileposts")
        self.tabs.currentChanged.connect(self._mp_tab_shown)
        rl.addWidget(self.tabs, 1)

        # Footer / status
        foot = QtWidgets.QHBoxLayout()
        self.status = QtWidgets.QLabel("Ready")
        self.status.setObjectName("muted")
        self.progress = QtWidgets.QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(6)
        self.progress.setFixedWidth(240)
        self.progress.setVisible(False)
        self.cancel_btn = QtWidgets.QPushButton("Cancel")
        self.cancel_btn.setVisible(False)
        self.cancel_btn.clicked.connect(self._cancel_fetch)
        foot.addWidget(self.status, 1)
        foot.addWidget(self.progress)
        foot.addWidget(self.cancel_btn)
        self.src_label = QtWidgets.QLabel()
        self.src_label.setOpenExternalLinks(True)
        self._src_links()
        foot.addWidget(self.src_label)
        outer.addLayout(foot)

    def _build_search_card(self):
        c1 = Card(1, "Find roads")
        c1.body.addWidget(muted("Search area"))
        seg = QtWidgets.QHBoxLayout()
        seg.setSpacing(0)
        self.area_group = QtWidgets.QButtonGroup(self)
        self.seg_view = Chip("Current view", True)
        self.seg_county = Chip("County / city", False)
        for name, b in (("segL", self.seg_view), ("segR", self.seg_county)):
            b.setObjectName(name)
            self.area_group.addButton(b)
            seg.addWidget(b, 1)
        self.area_group.setExclusive(True)
        self.area_group.buttonClicked.connect(lambda _b: self._mode_changed())
        c1.body.addLayout(seg)

        form = QtWidgets.QGridLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(8)
        self.county_label = muted("County")
        self.county_combo = QtWidgets.QComboBox()
        self.county_combo.setEditable(True)
        self.county_combo.setInsertPolicy(QtWidgets.QComboBox.NoInsert)
        self.county_combo.setMaxVisibleItems(18)
        self.county_combo.lineEdit().setPlaceholderText("Loading counties…")
        self.county_combo.currentIndexChanged.connect(self._county_changed)
        self.route_combo = QtWidgets.QComboBox()
        self.route_combo.setEditable(True)
        self.route_combo.setInsertPolicy(QtWidgets.QComboBox.NoInsert)
        self.route_combo.setMaxVisibleItems(18)
        self.route_combo.lineEdit().setClearButtonEnabled(True)
        self.route_combo.lineEdit().returnPressed.connect(self._fetch)
        self.route_combo.currentTextChanged.connect(lambda _t: self._update_fc_scope())
        self.route_combo.currentIndexChanged.connect(lambda _i: self._mp_follow_search())
        for cb in (self.county_combo, self.route_combo):
            cb.completer().setFilterMode(Qt.MatchContains)
            cb.completer().setCompletionMode(QtWidgets.QCompleter.PopupCompletion)
            cb.completer().setCaseSensitivity(Qt.CaseInsensitive)
        self.route_count = muted("")
        form.addWidget(self.county_label, 0, 0)
        form.addWidget(self.county_combo, 0, 1)
        form.addWidget(muted("Route"), 1, 0)
        form.addWidget(self.route_combo, 1, 1)
        form.addWidget(self.route_count, 2, 1)
        form.setColumnStretch(1, 1)
        c1.body.addLayout(form)

        c1.body.addWidget(muted("Route types (speed zones)"))
        chips = QtWidgets.QGridLayout()
        chips.setSpacing(6)
        self.type_chips = {}
        for i, (code, name) in enumerate(ROUTE_TYPES):
            ch = Chip(name, checked=True)
            ch.setToolTip("RTE_TYPE_CD = '%s'" % code)
            self.type_chips[code] = ch
            chips.addWidget(ch, i // 3, i % 3)
        c1.body.addLayout(chips)

        sp = QtWidgets.QHBoxLayout()
        sp.addWidget(muted("Speed"))
        self.min_speed = QtWidgets.QSpinBox()
        self.max_speed = QtWidgets.QSpinBox()
        for s, v in ((self.min_speed, 0), (self.max_speed, 75)):
            s.setRange(0, 85)
            s.setSingleStep(5)
            s.setValue(v)
            s.setSuffix(" mph")
            s.setAlignment(Qt.AlignCenter)
        sp.addWidget(self.min_speed, 1)
        sp.addWidget(muted("to"))
        sp.addWidget(self.max_speed, 1)
        c1.body.addLayout(sp)

        fb = QtWidgets.QHBoxLayout()
        self.fetch_btn = QtWidgets.QPushButton("Fetch speed zones")
        self.fetch_btn.setObjectName("primary")
        self.fetch_btn.setCursor(Qt.PointingHandCursor)
        self.fetch_btn.clicked.connect(self._fetch)
        self.fc_fetch_btn2 = QtWidgets.QPushButton("Functional class")
        self.fc_fetch_btn2.setCursor(Qt.PointingHandCursor)
        self.fc_fetch_btn2.clicked.connect(self._fetch_fc)
        self.vol_fetch_btn2 = QtWidgets.QPushButton("Traffic volume")
        self.vol_fetch_btn2.setCursor(Qt.PointingHandCursor)
        self.vol_fetch_btn2.clicked.connect(self._fetch_vol)
        fb0 = QtWidgets.QHBoxLayout()
        fb0.addWidget(self.fetch_btn, 1)
        c1.body.addLayout(fb0)
        fb.addWidget(self.fc_fetch_btn2, 1)
        fb.addWidget(self.vol_fetch_btn2, 1)
        c1.body.addLayout(fb)
        return c1

    def _build_settings_card(self):
        c2 = Card(None, "Speed sign settings")
        cols = QtWidgets.QHBoxLayout()
        cols.setSpacing(18)
        grid = QtWidgets.QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(8)
        self.sign_w = QtWidgets.QDoubleSpinBox()
        self.sign_w.setRange(0.01, 1e6)
        self.sign_w.setDecimals(2)
        self.sign_w.setValue(20.0)
        self.sign_w.setToolTip("Sign width in master units (height = width × 1.25)")
        auto = QtWidgets.QPushButton("Auto")
        auto.setToolTip("Size signs to suit the loaded speed zones (or the current view)")
        auto.clicked.connect(self._auto_size)
        self.color_mode = QtWidgets.QComboBox()
        self.color_mode.addItems(["Sign colours (white)", "Colour by speed"])
        self.line_w = QtWidgets.QSpinBox()
        self.line_w.setRange(0, 31)
        self.line_w.setValue(4)
        self.level_prefix = QtWidgets.QLineEdit("VDOT_SPEED")
        rows = [("Sign width", self.sign_w, auto), ("Line colour", self.color_mode, None),
                ("Line weight", self.line_w, None), ("Level prefix", self.level_prefix, None)]
        for r, (name, w, extra) in enumerate(rows):
            grid.addWidget(muted(name), r, 0)
            if extra:
                grid.addWidget(w, r, 1)
                grid.addWidget(extra, r, 2)
            else:
                grid.addWidget(w, r, 1, 1, 2)
        grid.setColumnStretch(1, 1)
        left = QtWidgets.QVBoxLayout()
        left.addLayout(grid)
        left.addStretch(1)
        cols.addLayout(left, 1)
        right = QtWidgets.QVBoxLayout()
        right.setSpacing(6)
        cols.addLayout(right, 1)
        c2.body.addLayout(cols)

        sign_row = QtWidgets.QHBoxLayout()
        sign_row.addWidget(SignPreview(55, False, (40, 50)))
        sign_row.addWidget(SignPreview(55, True, (40, 50)))
        tog = QtWidgets.QVBoxLayout()
        tog.setSpacing(4)
        self.t_start = Toggle("START signs", True)
        self.t_end = Toggle("END signs", True)
        tog.addWidget(self.t_start)
        tog.addWidget(self.t_end)
        sign_row.addSpacing(6)
        sign_row.addLayout(tog, 1)
        right.addLayout(sign_row)

        self.t_lines = Toggle("Draw zone lines", True)
        self.t_skip = Toggle("Hide END where next zone starts", True)
        self.t_skip.setToolTip("A new SPEED LIMIT sign already ends the previous zone")
        self.t_stagger = Toggle("Offset START right / END left", True)
        self.t_labels = Toggle("Route / speed labels", False)
        for t in (self.t_lines, self.t_skip, self.t_stagger, self.t_labels):
            right.addWidget(t)
        return c2

    def _build_speed_tab(self):
        scroll = QtWidgets.QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.viewport().setObjectName("leftViewport")
        w = QtWidgets.QWidget()
        w.setObjectName("leftCol")
        scroll.setWidget(w)
        lay = QtWidgets.QVBoxLayout(w)
        lay.setContentsMargins(0, 8, 6, 0)
        lay.setSpacing(8)

        stats, self.stat_widgets = stat_row((("zones", "Speed zones"), ("miles", "Zone miles"),
                                             ("range", "Speed range"), ("common", "Most common")))
        lay.addLayout(stats)

        lrow = QtWidgets.QHBoxLayout()
        self.legend = QtWidgets.QHBoxLayout()
        self.legend.setSpacing(12)
        lrow.addLayout(self.legend, 1)
        self.filter_edit = QtWidgets.QLineEdit()
        self.filter_edit.setPlaceholderText("Filter results…")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.setFixedWidth(180)
        self.filter_edit.textChanged.connect(self._apply_filter)
        lrow.addWidget(self.filter_edit)
        lay.addLayout(lrow)
        self._build_legend()

        self.table = make_table(self.COLS)
        self.table.setItemDelegateForColumn(0, SpeedBadgeDelegate(self.table))
        self.table.verticalHeader().setDefaultSectionSize(34)
        for c, cw in enumerate((70, 140, 95, 160, 160, 55, 105)):
            self.table.setColumnWidth(c, cw)
        hh = self.table.horizontalHeader()
        hh.setSectionResizeMode(3, QtWidgets.QHeaderView.Stretch)
        hh.setSectionResizeMode(4, QtWidgets.QHeaderView.Stretch)
        self.table.itemSelectionChanged.connect(self._selection_changed)
        self.table.setMinimumHeight(200)
        lay.addWidget(self.table, 1)

        self.empty = muted("Fetch speed zones to see them here.")
        self.empty.setAlignment(Qt.AlignCenter)
        self.empty.setMinimumHeight(200)
        lay.addWidget(self.empty, 1)
        self.table.setVisible(False)

        lay.addWidget(self._build_settings_card())

        ab = QtWidgets.QHBoxLayout()
        ab.addStretch(1)
        self.plot_sel_btn = QtWidgets.QPushButton("Plot selected")
        self.plot_sel_btn.setEnabled(False)
        self.plot_sel_btn.clicked.connect(lambda: self._plot(selected_only=True))
        self.plot_all_btn = QtWidgets.QPushButton("Plot all")
        self.plot_all_btn.setObjectName("primary")
        self.plot_all_btn.setEnabled(False)
        self.plot_all_btn.setCursor(Qt.PointingHandCursor)
        self.plot_all_btn.clicked.connect(lambda: self._plot(selected_only=False))
        ab.addWidget(self.plot_sel_btn)
        ab.addWidget(self.plot_all_btn)
        lay.addLayout(ab)
        return scroll

    def _build_fc_tab(self):
        w = QtWidgets.QWidget()
        lay = QtWidgets.QVBoxLayout(w)
        lay.setContentsMargins(0, 8, 0, 0)
        lay.setSpacing(8)

        top = QtWidgets.QHBoxLayout()
        top.addWidget(muted("Layers"))
        self.fc_layer_chips = {}
        for lid, label, _fields, on in FC_LAYERS:
            ch = Chip(label, on)
            ch.setToolTip("FC_%s layer" % label.replace("-", ""))
            self.fc_layer_chips[lid] = ch
            top.addWidget(ch)
        top.addStretch(1)
        self.fc_fetch_btn = QtWidgets.QPushButton("Fetch functional class")
        self.fc_fetch_btn.setObjectName("primary")
        self.fc_fetch_btn.setCursor(Qt.PointingHandCursor)
        self.fc_fetch_btn.clicked.connect(self._fetch_fc)
        top.addWidget(self.fc_fetch_btn)
        lay.addLayout(top)
        self.fc_scope = muted("Uses the search area and route from step 1.")
        lay.addWidget(self.fc_scope)

        stats, self.fc_stats = stat_row((("segs", "Segments"), ("miles", "Road miles"),
                                         ("classes", "Classes"), ("top", "Most miles")))
        lay.addLayout(stats)

        self.fc_table = make_table(self.FC_COLS)
        self.fc_table.setItemDelegateForColumn(3, ShareBarDelegate(self.fc_table))
        self.fc_table.verticalHeader().setDefaultSectionSize(28)
        self.fc_table.setIconSize(QtCore.QSize(28, 14))
        self.fc_table.setSelectionMode(QtWidgets.QAbstractItemView.NoSelection)
        self.fc_table.setFocusPolicy(Qt.NoFocus)
        for c, cw in enumerate((230, 75, 70, 190)):
            self.fc_table.setColumnWidth(c, cw)
        self.fc_table.horizontalHeader().setSectionResizeMode(0, QtWidgets.QHeaderView.Stretch)
        self.fc_table.itemChanged.connect(self._fc_item_changed)
        lay.addWidget(self.fc_table, 1)

        opts = QtWidgets.QHBoxLayout()
        opts.setSpacing(14)
        self.fc_weight_by_class = Toggle("Weight by class", True)
        self.fc_dash = Toggle("Dashed ramps", True)
        self.fc_legend = Toggle("Legend in view", True)
        self.fc_line_w = QtWidgets.QSpinBox()
        self.fc_line_w.setRange(0, 31)
        self.fc_line_w.setValue(3)
        self.fc_line_w.setEnabled(False)
        self.fc_line_w.setToolTip("Fixed line weight (when 'Weight by class' is off)")
        self.fc_weight_by_class.toggled.connect(lambda on: self.fc_line_w.setEnabled(not on))
        self.fc_prefix = QtWidgets.QLineEdit("VDOT_FC")
        self.fc_prefix.setFixedWidth(100)
        self.fc_prefix.setToolTip("Level prefix – one level per class, e.g. VDOT_FC_01_Interstate")
        for wd in (self.fc_weight_by_class, self.fc_line_w, self.fc_dash, self.fc_legend):
            opts.addWidget(wd)
        opts.addStretch(1)
        lay.addLayout(opts)

        opts2 = QtWidgets.QHBoxLayout()
        opts2.setSpacing(10)
        self.fc_labels = Toggle("Label roads", True)
        self.fc_labels.setToolTip("Write route and functional class along each road, in the class colour")
        self.fc_text = QtWidgets.QDoubleSpinBox()
        self.fc_text.setRange(0.01, 1e6)
        self.fc_text.setDecimals(2)
        self.fc_text.setValue(20.0)
        self.fc_text.setFixedWidth(100)
        self.fc_text.setToolTip("Label text height in master units (set automatically after each fetch)")
        self.fc_labels.toggled.connect(self.fc_text.setEnabled)
        opts2.addWidget(self.fc_labels)
        opts2.addWidget(muted("Text"))
        opts2.addWidget(self.fc_text)
        opts2.addStretch(1)
        opts2.addWidget(muted("Levels"))
        opts2.addWidget(self.fc_prefix)
        lay.addLayout(opts2)

        ab = QtWidgets.QHBoxLayout()
        all_btn = QtWidgets.QPushButton("Check all")
        all_btn.clicked.connect(lambda: self._fc_check_all(True))
        none_btn = QtWidgets.QPushButton("Clear")
        none_btn.clicked.connect(lambda: self._fc_check_all(False))
        ab.addWidget(all_btn)
        ab.addWidget(none_btn)
        ab.addStretch(1)
        self.fc_plot_btn = QtWidgets.QPushButton("Plot checked classes")
        self.fc_plot_btn.setObjectName("primary")
        self.fc_plot_btn.setEnabled(False)
        self.fc_plot_btn.setCursor(Qt.PointingHandCursor)
        self.fc_plot_btn.clicked.connect(self._plot_fc)
        ab.addWidget(self.fc_plot_btn)
        lay.addLayout(ab)
        return w

    def _build_vol_tab(self):
        w = QtWidgets.QWidget()
        lay = QtWidgets.QVBoxLayout(w)
        lay.setContentsMargins(0, 8, 0, 0)
        lay.setSpacing(8)

        top = QtWidgets.QHBoxLayout()
        top.addWidget(muted("Year"))
        self.vol_year_combo = QtWidgets.QComboBox()
        for label, url in VOL_SOURCES:
            self.vol_year_combo.addItem(label, url)
        self.vol_year_combo.setToolTip("VDOT traffic volume (AADT) publication year")
        top.addWidget(self.vol_year_combo)
        self.vol_dedupe = Toggle("Main direction only", True)
        self.vol_dedupe.setToolTip("Divided roads report the same two-way ADT on both carriageways –\n"
                                   "keep only the prime direction (ramps from both sides are kept)")
        top.addWidget(self.vol_dedupe)
        top.addStretch(1)
        self.vol_fetch_btn = QtWidgets.QPushButton("Fetch traffic volume")
        self.vol_fetch_btn.setObjectName("primary")
        self.vol_fetch_btn.setCursor(Qt.PointingHandCursor)
        self.vol_fetch_btn.clicked.connect(self._fetch_vol)
        top.addWidget(self.vol_fetch_btn)
        lay.addLayout(top)
        srow = QtWidgets.QHBoxLayout()
        self.vol_scope = muted("Uses the search area and route from step 1.")
        srow.addWidget(self.vol_scope, 1)
        self.vol_count = muted("")
        srow.addWidget(self.vol_count)
        lay.addLayout(srow)

        stats, self.vol_stats = stat_row((("segs", "Segments"), ("miles", "Road miles"),
                                          ("peak", "Peak ADT"), ("avg", "Avg ADT (by miles)"),
                                          ("vmt", "Daily VMT")))
        lay.addLayout(stats)

        lrow = QtWidgets.QHBoxLayout()
        lrow.setSpacing(4)
        self.vol_chips = {}
        for ci in list(range(len(VOL_CLASSES))) + [-1]:
            name, rgb, _w = vol_info(ci)
            ch = Chip(name.replace(" – ", "–").replace(",000", "k"), True)
            ch.setIcon(swatch_icon(rgb, w=14, h=10))
            ch.setToolTip("Show / hide ADT %s" % name)
            ch.toggled.connect(lambda _on: self._apply_vol_filter())
            self.vol_chips[ci] = ch
            lrow.addWidget(ch)
        lrow.addStretch(1)
        self.vol_filter = QtWidgets.QLineEdit()
        self.vol_filter.setPlaceholderText("Filter route / location…")
        self.vol_filter.setClearButtonEnabled(True)
        self.vol_filter.setFixedWidth(170)
        self.vol_filter.textChanged.connect(lambda _t: self._apply_vol_filter())
        lrow.addWidget(self.vol_filter)
        lay.addLayout(lrow)

        self.vol_table = make_table(self.VOL_COLS)
        self.vol_table.setItemDelegateForColumn(4, AdtBadgeDelegate(self.vol_table))
        self.vol_table.verticalHeader().setDefaultSectionSize(26)
        self.vol_table.setMinimumHeight(220)
        for c, cw in enumerate((104, 62, 62, 52, 78, 66, 56, 46, 150, 150)):
            self.vol_table.setColumnWidth(c, cw)
        self.vol_table.horizontalHeader().setStretchLastSection(True)
        self.vol_table.itemSelectionChanged.connect(self._vol_selection_changed)
        lay.addWidget(self.vol_table, 1)
        self.vol_empty = muted("Fetch traffic volumes to see ADT by milepost here.")
        self.vol_empty.setAlignment(Qt.AlignCenter)
        self.vol_empty.setMinimumHeight(220)
        lay.addWidget(self.vol_empty, 1)
        self.vol_table.setVisible(False)

        opts = QtWidgets.QHBoxLayout()
        opts.setSpacing(12)
        self.vol_weight_by = Toggle("Weight by volume", True)
        self.vol_line_w = QtWidgets.QSpinBox()
        self.vol_line_w.setRange(0, 31)
        self.vol_line_w.setValue(3)
        self.vol_line_w.setEnabled(False)
        self.vol_line_w.setToolTip("Fixed line weight (when 'Weight by volume' is off)")
        self.vol_weight_by.toggled.connect(lambda on: self.vol_line_w.setEnabled(not on))
        self.vol_legend = Toggle("ADT legend", True)
        self.vol_legend.setToolTip("ADT colour legend, drawn at the top of the milepost table\n"
                                   "in the open space nearest the plotted roads")
        self.vol_table_dgn = Toggle("Milepost table in drawing", True)
        self.vol_table_dgn.setToolTip("Route / From MP / To MP / Miles / ADT / Truck % table, combined with the\n"
                                      "ADT legend and placed in the open space nearest the plotted roads")
        for wd in (self.vol_weight_by, self.vol_line_w, self.vol_legend, self.vol_table_dgn):
            opts.addWidget(wd)

        self.vol_labels = Toggle("ADT labels", True)
        self.vol_labels.setToolTip("Write route and ADT along each segment, in the volume colour")
        self.vol_text = QtWidgets.QDoubleSpinBox()
        self.vol_text.setRange(0.01, 1e6)
        self.vol_text.setDecimals(2)
        self.vol_text.setValue(20.0)
        self.vol_text.setFixedWidth(84)
        self.vol_text.setToolTip("Label / table text height in master units (set automatically after each fetch)")
        self.vol_prefix = QtWidgets.QLineEdit("VDOT_VOL")
        self.vol_prefix.setFixedWidth(120)
        self.vol_prefix.setToolTip("Level prefix – one level per ADT class, e.g. VDOT_VOL_4_10K_20K")
        opts.addWidget(self.vol_labels)
        opts.addWidget(muted("Text"))
        opts.addWidget(self.vol_text)
        opts.addStretch(1)
        lay.addLayout(opts)

        ab = QtWidgets.QHBoxLayout()
        ab.addWidget(muted("Levels"))
        ab.addWidget(self.vol_prefix)
        ab.addStretch(1)
        self.vol_plot_sel_btn = QtWidgets.QPushButton("Plot selected")
        self.vol_plot_sel_btn.setEnabled(False)
        self.vol_plot_sel_btn.clicked.connect(lambda: self._plot_vol(selected_only=True))
        self.vol_plot_btn = QtWidgets.QPushButton("Plot shown")
        self.vol_plot_btn.setObjectName("primary")
        self.vol_plot_btn.setEnabled(False)
        self.vol_plot_btn.setCursor(Qt.PointingHandCursor)
        self.vol_plot_btn.clicked.connect(lambda: self._plot_vol(selected_only=False))
        ab.addWidget(self.vol_plot_sel_btn)
        ab.addWidget(self.vol_plot_btn)
        lay.addLayout(ab)
        return w

    def _build_mp_tab(self):
        scroll = QtWidgets.QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.viewport().setObjectName("leftViewport")
        w = QtWidgets.QWidget()
        w.setObjectName("leftCol")
        scroll.setWidget(w)
        lay = QtWidgets.QVBoxLayout(w)
        lay.setContentsMargins(0, 8, 6, 0)
        lay.setSpacing(8)
        self.mp_ready = SHAPELY_ERROR is None
        self.mp_busy = self.mp_committing = False
        if not self.mp_ready:
            msg = muted("The milepost tool needs Shapely 2.1.2 in Bentley Python (%s).\n"
                        "Run this once in PowerShell, then reload the script:" % SHAPELY_ERROR)
            msg.setWordWrap(True)
            cmd = QtWidgets.QLineEdit(SHAPELY_PIP)
            cmd.setReadOnly(True)
            copy = QtWidgets.QPushButton("Copy command")
            copy.clicked.connect(lambda: QtWidgets.QApplication.clipboard().setText(SHAPELY_PIP))
            row = QtWidgets.QHBoxLayout()
            row.addWidget(cmd, 1)
            row.addWidget(copy)
            lay.addWidget(msg)
            lay.addLayout(row)
            lay.addStretch(1)
            return scroll

        self.mp_cancel = threading.Event()
        self.mp_job = 0
        self.mp_loaded = False
        self.mp_counties, self.mp_groups, self.mp_variants = [], [], []
        self.mp_route = self.mp_plan = None
        self.mp_client = Client(self.mp_cancel, self.mp_progress.emit)
        self.mp_progress.connect(lambda t: self.mp_busy and self._set_status(t))

        sel = QtWidgets.QGridLayout()
        sel.setHorizontalSpacing(8)
        sel.setVerticalSpacing(6)
        sel.setColumnStretch(1, 1)
        self.mp_county = QtWidgets.QComboBox()
        self.mp_county.setEditable(True)
        self.mp_county.setInsertPolicy(QtWidgets.QComboBox.NoInsert)
        self.mp_county.setMaxVisibleItems(18)
        self.mp_county.lineEdit().setPlaceholderText("Open this tab to load counties…")
        self.mp_county.completer().setFilterMode(Qt.MatchContains)
        self.mp_county.completer().setCompletionMode(QtWidgets.QCompleter.PopupCompletion)
        self.mp_county.currentIndexChanged.connect(self._mp_county_changed)
        self.mp_road = QtWidgets.QComboBox()
        self.mp_road.setMaxVisibleItems(18)
        self.mp_road.currentIndexChanged.connect(self._mp_road_changed)
        self.mp_variant = QtWidgets.QComboBox()
        self.mp_variant.currentIndexChanged.connect(self._mp_variant_changed)
        for r, (label, cb) in enumerate((("County", self.mp_county), ("Road", self.mp_road),
                                         ("Direction / LRS route ID", self.mp_variant))):
            sel.addWidget(muted(label), r, 0)
            sel.addWidget(cb, r, 1)
        lay.addLayout(sel)
        self.mp_details = muted("Official VDOT LRS routes, calibrated in miles. Mileage never resets at "
                                "the county line – only the .0 / .5 measures inside the county are placed.")
        self.mp_details.setWordWrap(True)
        self.mp_details.setTextInteractionFlags(Qt.TextSelectableByMouse)
        lay.addWidget(self.mp_details)

        defaults = MpStyle()
        grid = QtWidgets.QGridLayout()
        grid.setHorizontalSpacing(8)
        grid.setVerticalSpacing(6)

        def dspin(value, tip):
            s = QtWidgets.QDoubleSpinBox()
            s.setRange(0.0, 100000.0)
            s.setDecimals(2)
            s.setValue(value)
            s.setFixedWidth(84)
            s.setToolTip(tip + " (feet in the model)")
            return s

        def medit(tip):
            e = QtWidgets.QLineEdit()
            e.setValidator(QtGui.QDoubleValidator(0.0, 1e6, 3, e))
            e.setFixedWidth(84)
            e.setPlaceholderText("auto")
            e.setToolTip(tip)
            return e

        self.mp_begin = medit("First LRS measure (miles); fills in when a direction is chosen")
        self.mp_end = medit("Last LRS measure (miles); fills in when a direction is chosen")
        self.mp_side = QtWidgets.QComboBox()
        self.mp_side.addItems(["Left", "Right"])
        self.mp_side.setToolTip("Marker side, relative to increasing LRS measure")
        self.mp_width = dspin(defaults.width_feet, "Milepost panel width")
        self.mp_offset = dspin(defaults.offset_feet, "Distance from road to panel")
        self.mp_text = dspin(defaults.text_feet, "Digit height (max one third of panel width)")
        for c, (label, wd) in enumerate((("Begin mile", self.mp_begin), ("End mile", self.mp_end),
                                         ("Side", self.mp_side))):
            grid.addWidget(muted(label), 0, c * 2)
            grid.addWidget(wd, 0, c * 2 + 1)
        for c, (label, wd) in enumerate((("Panel width", self.mp_width), ("Offset", self.mp_offset),
                                         ("Digit height", self.mp_text))):
            grid.addWidget(muted(label), 1, c * 2)
            grid.addWidget(wd, 1, c * 2 + 1)
        grid.setColumnStretch(6, 1)
        lay.addLayout(grid)

        lines = QtWidgets.QGridLayout()
        lines.setHorizontalSpacing(8)
        lines.setVerticalSpacing(6)
        lines.setColumnStretch(1, 1)
        for c, h in enumerate(("", "Level (created if missing)", "Colour", "Weight")):
            if h:
                lines.addWidget(muted(h), 0, c)
        self.mp_draw_county = Toggle("Milepost county line", False)
        self.mp_draw_county.setToolTip("Draw the authoritative county boundary")
        self.mp_lines = {}
        for r, (key, label, lvl, col, wt) in enumerate((
                ("road", "Road line", ROAD_LEVEL, "#FF0000", 8),
                ("tick", "Milepost leader", TICK_LEVEL, "#FFFFFF", 8),
                ("county", None, COUNTY_LEVEL, "#FFFF00", 5)), 1):
            lines.addWidget(self.mp_draw_county if label is None else muted(label), r, 0)
            lv = QtWidgets.QLineEdit(lvl)
            wsp = QtWidgets.QSpinBox()
            wsp.setRange(0, 31)
            wsp.setValue(wt)
            wsp.setFixedWidth(56)
            wsp.setToolTip("MicroStation line weight 0-31")
            btn = self._mp_color_btn(col)
            lines.addWidget(lv, r, 1)
            lines.addWidget(btn, r, 2)
            lines.addWidget(wsp, r, 3)
            self.mp_lines[key] = (lv, btn, wsp)
        lay.addLayout(lines)
        self.mp_coords = Toggle("Label latitude / longitude and State Plane coordinates at each milepost", False)
        lay.addWidget(self.mp_coords)

        self.mp_report = QtWidgets.QPlainTextEdit()
        self.mp_report.setReadOnly(True)
        self.mp_report.setPlaceholderText("Generation report appears here.")
        self.mp_report.setFont(QtGui.QFont("Consolas", 9))
        self.mp_report.setMinimumHeight(110)
        lay.addWidget(self.mp_report, 1)

        ab = QtWidgets.QHBoxLayout()
        ab.addWidget(muted("Editable LRS reference annotations – not an inventory of existing signs."), 1)
        self.mp_cancel_btn = QtWidgets.QPushButton("Cancel")
        self.mp_cancel_btn.setEnabled(False)
        self.mp_cancel_btn.clicked.connect(self._mp_cancel_clicked)
        self.mp_gen_btn = QtWidgets.QPushButton("Generate mileposts")
        self.mp_gen_btn.setObjectName("primary")
        self.mp_gen_btn.setCursor(Qt.PointingHandCursor)
        self.mp_gen_btn.setEnabled(False)
        self.mp_gen_btn.clicked.connect(self._mp_generate)
        ab.addWidget(self.mp_cancel_btn)
        ab.addWidget(self.mp_gen_btn)
        lay.addLayout(ab)
        return scroll

    def _mp_color_btn(self, hexcol):
        b = QtWidgets.QPushButton()
        b.setFixedWidth(64)
        b.setCursor(Qt.PointingHandCursor)

        def setc(h):
            b.setProperty("hex", h.upper())
            b.setIcon(swatch_icon(tuple(int(h[i:i + 2], 16) for i in (1, 3, 5)), w=28, h=14))
            b.setToolTip("Line colour %s – click to change" % h.upper())

        def pick():
            c = QtWidgets.QColorDialog.getColor(QtGui.QColor(b.property("hex")), self, "Line colour")
            if c.isValid():
                setc(c.name())

        b.clicked.connect(pick)
        setc(hexcol)
        return b

    def _build_legend(self):
        while self.legend.count():
            it = self.legend.takeAt(0)
            if it.widget():
                it.widget().deleteLater()
        prev = 0
        for limit, rgb in SPEED_RAMP:
            text = "≤%d" % limit if prev == 0 else ("%d–%d" % (prev + 5, limit) if limit < 999 else "%d+" % (prev + 5))
            prev = limit
            sw = QtWidgets.QLabel()
            sw.setFixedSize(16, 6)
            sw.setStyleSheet("background: rgb(%d,%d,%d); border-radius: 3px;" % rgb)
            lb = QtWidgets.QLabel(text)
            lb.setObjectName("statLabel")
            self.legend.addWidget(sw)
            self.legend.addWidget(lb)
        self.legend.addStretch(1)

    # --------------------------------------------------------------- state
    def _set_status(self, text, color=None):
        self._status_color = color
        self.status.setText(text)
        self.status.setStyleSheet("color: %s;" % (color or C_MUTED))

    # --------------------------------------------------------------- theme
    def _src_links(self):
        link = '<a style="color:%s;text-decoration:none" href="%s">%s ↗</a>'
        self.src_label.setText("&nbsp;&nbsp;".join(
            link % (C_MUTED, url, name) for url, name in
            ((SERVICE_URL, "Speed service"), (FC_URL, "Functional class service"),
             (VOL_URL, "Traffic volume service"), (ROUTES.rsplit("/", 1)[0], "LRS milepost service"))))

    def _theme_btn_text(self):
        dark = self.theme_name == "dark"
        self.theme_btn.setText("☀  Light" if dark else "☾  Dark")
        self.theme_btn.setToolTip("Switch to %s mode" % ("light" if dark else "dark"))

    def _toggle_theme(self):
        self._apply_theme("light" if self.theme_name == "dark" else "dark")

    def _apply_theme(self, name):
        old = dict(THEME)
        self.theme_name = name
        self.setStyleSheet(theme_style(name))
        self.settings.setValue("theme", name)
        self._theme_btn_text()
        self._src_links()
        key = next((k for k, v in old.items() if k != "name" and v == self._status_color), None)
        self._set_status(self.status.text(), THEME[key] if key else None)
        self._refresh_gcs()
        for w in self.findChildren(QtWidgets.QWidget):
            w.update()

    def _refresh_gcs(self):
        self.dgn = Dgn()
        if self.dgn.gcs is not None:
            self.gcs_pill.setText("●  GCS  %s" % self.dgn.gcs.GetName())
            self.gcs_pill.setStyleSheet("background: rgba(46,204,113,0.15); color: %s;" % C_OK)
            self.gcs_btn.setVisible(False)
        else:
            self.gcs_pill.setText("●  No GCS on model")
            self.gcs_pill.setStyleSheet("background: rgba(255,93,93,0.15); color: %s;" % C_ERR)
            self.gcs_btn.setVisible(True)

    def _assign_gcs(self):
        items = ["VA83-SF  (Virginia State Plane South, US ft)",
                 "VA83-NF  (Virginia State Plane North, US ft)",
                 "VA83-S   (Virginia State Plane South, metres)",
                 "VA83-N   (Virginia State Plane North, metres)"]
        item, ok = QtWidgets.QInputDialog.getItem(self, "Assign Geographic Coordinate System",
                                                  "The active model needs a GCS to place VDOT data:",
                                                  items, 0, False)
        if not ok:
            return
        key = item.split()[0]
        model = ISessionMgr.ActiveDgnModelRef
        gcs = DgnGCS.CreateGCS(key, model)
        if gcs is None:
            self._set_status("Could not create GCS %s from the library." % key, C_ERR)
            return
        gcs.ToModel(model, True, True, True, True)
        self._refresh_gcs()
        self._set_status("Assigned GCS %s to the active model." % key, C_OK)

    @staticmethod
    def _nice(v):
        mag = 10 ** math.floor(math.log10(max(v, 1e-6)))
        return round(v / mag) * mag

    def _auto_size(self):
        """Size signs to the loaded speed zones (or the current view if none are loaded)."""
        if self.dgn.gcs is None:
            return
        ext = self.dgn.extent_master(self.features) if self.features else None
        if ext:
            self.sign_w.setValue(self._nice(max(ext / 35.0, 5.0)))
        else:
            self.sign_w.setValue(self._nice(self.dgn.view_width_master() / 45.0))

    def _auto_fc_text(self):
        if self.dgn.gcs is None or not self.fc_features:
            return
        ext = self.dgn.extent_master(self.fc_features)
        if ext:
            self.fc_text.setValue(self._nice(max(ext / 250.0, 2.0)))

    def _auto_vol_text(self):
        if self.dgn.gcs is None or not self.vol_features:
            return
        ext = self.dgn.extent_master(self.vol_features)
        if ext:
            self.vol_text.setValue(self._nice(max(ext / 250.0, 2.0)))

    def _busy(self, busy):
        for b in (self.fetch_btn, self.fc_fetch_btn, self.fc_fetch_btn2, self.vol_fetch_btn, self.vol_fetch_btn2):
            b.setEnabled(not busy)
        self.cancel_btn.setVisible(busy and self.worker is not None)
        self.plot_all_btn.setEnabled(not busy and bool(self.features))
        self.plot_sel_btn.setEnabled(not busy and bool(self.table.selectionModel().selectedRows()))
        self.fc_plot_btn.setEnabled(not busy and bool(self.fc_features))
        self.vol_plot_btn.setEnabled(not busy and bool(self._vol_rows()))
        self.vol_plot_sel_btn.setEnabled(not busy and bool(self.vol_table.selectionModel().selectedRows()))
        self.progress.setVisible(busy)
        QtWidgets.QApplication.processEvents()

    # ------------------------------------------------------ county / route
    def _lookup(self, fn, on_done, on_fail=None):
        w = LookupWorker(fn, self)
        self.lookups.add(w)
        w.done.connect(on_done)
        w.failed.connect(on_fail or (lambda m: self._set_status("⚠  " + m, C_ERR)))
        w.finished.connect(lambda: self.lookups.discard(w))
        w.start()

    def _load_counties(self):
        def fn():
            names = [n for n in distinct_values(SERVICE_URL, "FROM_JURISDICTION") if n.lower() != "statewide"]
            codes = {}
            try:
                page = _http_json(JURIS_URL + "/query", {"where": "1=1", "outFields": "NAMELSAD,JURIS_CODE",
                                                         "returnGeometry": "false", "resultRecordCount": 2000,
                                                         "f": "json"})
                for f in page.get("features", []):
                    a = f["attributes"]
                    if a.get("NAMELSAD") and a.get("JURIS_CODE"):
                        codes[juris_key(a["NAMELSAD"])] = a["JURIS_CODE"]
            except Exception:  # noqa: BLE001 - FC falls back to the speed-zone extent
                pass
            return sorted(set(names), key=juris_sort_key), codes

        def fail(msg):
            self.county_combo.lineEdit().setPlaceholderText("Counties unavailable – reopen to retry")
            self._set_status("⚠  Could not load counties: %s" % msg, C_ERR)

        self._lookup(fn, self._on_counties, fail)

    def _on_counties(self, res):
        names, self.juris_codes = res
        cb = self.county_combo
        cb.blockSignals(True)
        cb.clear()
        last_group = None
        for n in names:
            g = juris_sort_key(n)[0]
            if last_group is not None and g != last_group:
                cb.insertSeparator(cb.count())
            last_group = g
            cb.addItem(n)
        cb.setCurrentIndex(-1)
        cb.setEditText("")
        cb.blockSignals(False)
        cb.lineEdit().setPlaceholderText("Choose a county or city…  (%d)" % len(names))
        if self.status.text() == "Ready":
            self._set_status("Loaded %d counties, cities and towns." % len(names))

    def current_county(self):
        text = self.county_combo.currentText().strip()
        i = self.county_combo.findText(text, Qt.MatchFixedString) if text else -1
        return self.county_combo.itemText(i) if i >= 0 else None

    def _mode(self):
        return "county" if self.seg_county.isChecked() else "view"

    def _mode_changed(self):
        m = self._mode()
        self.county_label.setVisible(m == "county")
        self.county_combo.setVisible(m == "county")
        if m != "county":
            self.route_token += 1
            if self.route_combo.count():
                self.route_combo.clear()
            self.route_count.setText("")
        elif not self.route_combo.count() and self.current_county():
            self._county_changed()
        ph = {"view": "Route (optional)…  e.g. I-81, US-29, VA-7",
              "county": "Pick a county first"}[m]
        if not (m == "county" and self.route_combo.count()):
            self.route_combo.lineEdit().setPlaceholderText(ph)
        self._update_fc_scope()

    def _county_changed(self, *_):
        name = self.current_county()
        if not name:
            return
        if not self.seg_county.isChecked():
            self.seg_county.setChecked(True)
            self._mode_changed()
        self.route_token += 1
        tok = self.route_token
        self.route_combo.clear()
        self.route_combo.lineEdit().setPlaceholderText("Loading routes in %s…" % name)
        self.route_count.setText("")
        q = sql_str(name)
        where = "FROM_JURISDICTION = %s OR TO_JURISDICTION = %s" % (q, q)
        self._lookup(lambda: group_routes(distinct_values(SERVICE_URL, "ROUTE_COMMON_NAME", where)),
                     lambda groups: self._on_routes(tok, name, groups))
        self._update_fc_scope()

    def _on_routes(self, tok, county, groups):
        if tok != self.route_token:
            return
        cb = self.route_combo
        cb.blockSignals(True)
        cb.clear()
        cb.addItem("All routes in %s" % county, None)
        for label, names in groups:
            cb.addItem(label, names)
            if len(names) > 1:
                cb.setItemData(cb.count() - 1, "Directions: " + ", ".join(names), Qt.ToolTipRole)
        cb.setCurrentIndex(-1)
        cb.setEditText("")
        cb.lineEdit().setPlaceholderText("Choose a route…")
        cb.setToolTip("Pick a route, or leave blank to search all routes in %s" % county)
        cb.blockSignals(False)
        self.route_count.setText("%d routes with posted speed zones" % len(groups))
        self._update_fc_scope()
        self._mp_follow_search()

    def _route_choice(self):
        """(exact route names or None, free text) for the route box."""
        cb = self.route_combo
        text = cb.currentText().strip()
        i = cb.findText(text, Qt.MatchFixedString) if text else -1
        if i >= 0:
            data = cb.itemData(i)
            return (list(data), cb.itemText(i)) if data else (None, "")
        return None, text

    def _update_fc_scope(self):
        if not hasattr(self, "fc_scope"):
            return
        m = self._mode()
        names, text = self._route_choice()
        area = {"view": "current view",
                "county": self.current_county() or "pick a county"}[m]
        route = ("  ·  Route: %s" % text) if (names or text) else ""
        self.fc_scope.setText("Area: %s%s     (set in step 1)" % (area, route))
        if hasattr(self, "vol_scope"):
            self.vol_scope.setText("Area: %s%s     (set in step 1)" % (area, route))

    # ---------------------------------------------------------------- fetch
    def _view_envelope(self):
        if self.dgn.gcs is None:
            self._set_status("Assign a GCS to the model to query by view.", C_ERR)
            return None
        env = self.dgn.view_envelope_ll()
        if env is None:
            self._set_status("No active view found.", C_ERR)
        return env

    def _start_fetch(self, jobs, on_done):
        self.worker = FetchWorker(jobs, self)
        self.worker.progress.connect(self._on_progress)
        self.worker.message.connect(lambda m: self._set_status(m))
        self.worker.done.connect(on_done)
        self.worker.failed.connect(self._on_failed)
        self.progress.setRange(0, 0)
        self._busy(True)
        self.worker.start()

    def _fetch(self):
        self._refresh_gcs()
        names, route = self._route_choice()
        types = [c for c, ch in self.type_chips.items() if ch.isChecked()]
        if not types:
            self._set_status("Select at least one route type.", C_WARN)
            return
        if self.min_speed.value() > self.max_speed.value():
            self._set_status("Minimum speed is greater than maximum speed.", C_WARN)
            return
        m = self._mode()
        envelope = county = None
        if m == "view":
            envelope = self._view_envelope()
            if envelope is None:
                return
        elif m == "county":
            county = self.current_county()
            if not county:
                self._set_status("Choose a county or city from the list.", C_WARN)
                self.county_combo.setFocus()
                return

        where = build_where(route, types if len(types) < len(ROUTE_TYPES) else [],
                            self.min_speed.value(), self.max_speed.value(), county, names)
        self._start_fetch([{"url": SERVICE_URL, "where": where, "envelope": envelope, "fields": OUT_FIELDS,
                            "tag": "speed", "label": "speed zones"}], self._on_fetched)

    def _fetch_fc(self):
        self._refresh_gcs()
        layers = [l for l in FC_LAYERS if self.fc_layer_chips[l[0]].isChecked()]
        if not layers:
            self._set_status("Select at least one functional-class layer.", C_WARN)
            return
        m = self._mode()
        names, text = self._route_choice()
        route_where, note = None, ""
        if names or text:
            route_where = fc_route_where(names or [normalize_route(text)])
            if route_where is None:
                note = "  (route filter skipped – only numbered routes can be matched)"
        envelope = county = code = None
        if m == "view":
            envelope = self._view_envelope()
            if envelope is None:
                return
        elif m == "county":
            county = self.current_county()
            if not county:
                self._set_status("Choose a county or city from the list.", C_WARN)
                return
            code = self.juris_codes.get(juris_key(county))

        def jobs():
            env = envelope
            if county:
                q = sql_str(county)
                env = ((query_extent(JURIS_URL, "JURIS_CODE = %s" % sql_str(code)) if code else None) or
                       query_extent(SERVICE_URL, "FROM_JURISDICTION = %s OR TO_JURISDICTION = %s" % (q, q)))
                if env is None:
                    raise RuntimeError("Could not determine the extent of %s." % county)
            out = []
            for lid, label, fields, _on in layers:
                clauses = [route_where] if route_where else []
                use_env = env
                if code and lid != 2:
                    clauses.append("JURIS_NO = %s" % sql_str(code))
                    use_env = None
                out.append({"url": "%s/%d" % (FC_URL, lid), "where": " AND ".join(clauses) or "1=1",
                            "envelope": use_env, "fields": fields, "tag": lid,
                            "label": "%s functional class" % label.lower()})
            return out

        self._fc_note = note
        self._start_fetch(jobs, self._on_fc_fetched)

    def _fetch_vol(self):
        self._refresh_gcs()
        names, text = self._route_choice()
        m = self._mode()
        envelope = county = None
        if m == "view":
            envelope = self._view_envelope()
            if envelope is None:
                return
        elif m == "county":
            county = self.current_county()
            if not county:
                self._set_status("Choose a county or city from the list.", C_WARN)
                self.county_combo.setFocus()
                return
        self.vol_year = self.vol_year_combo.currentText()
        where = vol_where(county, names, text, self.vol_dedupe.isChecked())
        self._start_fetch([{"url": self.vol_year_combo.currentData(), "where": where, "envelope": envelope,
                            "fields": VOL_FIELDS, "tag": "vol",
                            "label": "%s traffic volumes" % self.vol_year}], self._on_vol_fetched)

    def _cancel_fetch(self):
        if self.worker:
            self.worker.cancel()

    def _on_progress(self, cur, total):
        if total > LARGE_RESULT_WARNING and cur == 0:
            self._set_status("Large request (%d features) – this may take a minute…" % total, C_WARN)
        self.progress.setRange(0, total)
        self.progress.setValue(cur)

    def _on_failed(self, msg):
        self.worker = None
        self._busy(False)
        self._set_status("⚠  " + msg, C_ERR)

    def _on_fetched(self, features):
        self.worker = None
        self.features = features
        self._populate()
        self._busy(False)
        self.tabs.setCurrentIndex(0)
        if features:
            self._auto_size()
            self._set_status("Loaded %d speed zones from VDOT  ·  sign width set to %g to suit the area."
                             % (len(features), self.sign_w.value()), C_OK)
        else:
            self._set_status("No speed zones matched your search.", C_WARN)

    def _on_fc_fetched(self, features):
        self.worker = None
        self.fc_features = features
        self._populate_fc()
        self._auto_fc_text()
        self._busy(False)
        self._fc_update_plot_btn()
        self.tabs.setCurrentIndex(1)
        if features:
            self._set_status("Loaded %d functional-class segments.%s" % (len(features), self._fc_note), C_OK)
        else:
            self._set_status("No functional-class segments found.%s" % self._fc_note, C_WARN)

    def _on_vol_fetched(self, features):
        self.worker = None
        self.vol_features = features
        self._populate_vol()
        self._auto_vol_text()
        self._busy(False)
        self.tabs.setCurrentIndex(2)
        if features:
            self._set_status("Loaded %d traffic-volume segments (ADT %s)." % (len(features), self.vol_year), C_OK)
        else:
            self._set_status("No traffic-volume segments matched your search.", C_WARN)

    # --------------------------------------------------------------- tables
    def _populate(self):
        self.table.setSortingEnabled(False)
        self.table.setRowCount(0)
        self.table.setRowCount(len(self.features))
        speeds, miles = {}, 0.0
        for r, f in enumerate(self.features):
            a = f.get("attributes", {})
            sp = a.get("CAR_SPEED_LIMIT") or 0
            speeds[sp] = speeds.get(sp, 0) + 1
            zone_mi = feature_miles(f)
            miles += zone_mi
            it = QtWidgets.QTableWidgetItem()
            it.setData(Qt.DisplayRole, sp)
            it.setData(Qt.UserRole, r)
            truck = a.get("TRUCK_SPEED_LIMIT")
            it.setToolTip("Car %s mph%s\n%s · %s" % (sp, ("  ·  Truck %s mph" % truck) if truck and truck != sp else "",
                                                     a.get("SPEEDZONE_TYPE_DSC") or "", a.get("AUTHORITY_DSC") or ""))
            self.table.setItem(r, 0, it)
            vals = [a.get("ROUTE_COMMON_NAME"), a.get("RTE_TYPE_NM"), a.get("START_LABEL"),
                    a.get("END_LABEL"), None, a.get("LOC_COMP_DIRECTIONALITY_NAME")]
            for c, v in enumerate(vals, start=1):
                item = QtWidgets.QTableWidgetItem()
                if c == 5:
                    item.setData(Qt.DisplayRole, round(zone_mi, 2))
                else:
                    item.setText(str(v or ""))
                    item.setToolTip(str(v or ""))
                self.table.setItem(r, c, item)
        self.table.setSortingEnabled(True)
        self.empty.setVisible(not self.features)
        self.table.setVisible(bool(self.features))

        sw = self.stat_widgets
        sw["zones"].setText("{:,}".format(len(self.features)) if self.features else "—")
        sw["miles"].setText("{:,.1f}".format(miles) if self.features else "—")
        if speeds:
            ks = sorted(k for k in speeds if k)
            sw["range"].setText("%d–%d" % (ks[0], ks[-1]) if ks else "—")
            common = max(speeds.items(), key=lambda kv: kv[1])[0]
            sw["common"].setText("%d mph" % common)
        else:
            sw["range"].setText("—")
            sw["common"].setText("—")
        self._apply_filter(self.filter_edit.text())

    def _populate_fc(self):
        stats = {}
        for f in self.fc_features:
            cid = fc_class_id(f.get("attributes") or {})
            f["_cid"] = cid
            s = stats.setdefault(cid, [0, 0.0])
            s[0] += 1
            s[1] += feature_miles(f)
        total = sum(v[1] for v in stats.values()) or 1.0
        cids = sorted(stats) if stats else [c for c in FC_CLASSES if c < 10]
        t = self.fc_table
        t.blockSignals(True)
        t.setRowCount(len(cids))
        for r, cid in enumerate(cids):
            name, rgb, _w, style = FC_CLASSES[cid]
            cnt, mi = stats.get(cid, (0, 0.0))
            it = QtWidgets.QTableWidgetItem(swatch_icon(rgb, style != 0), name)
            it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Unchecked if cid in self.fc_unchecked else Qt.Checked)
            it.setData(Qt.UserRole, cid)
            t.setItem(r, 0, it)
            for c, v in ((1, "{:,}".format(cnt) if stats else "—"), (2, "{:,.1f}".format(mi) if stats else "—")):
                item = QtWidgets.QTableWidgetItem(v)
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                t.setItem(r, c, item)
            bar = QtWidgets.QTableWidgetItem()
            bar.setData(Qt.UserRole, mi / total if stats else 0.0)
            bar.setData(Qt.UserRole + 1, rgb)
            t.setItem(r, 3, bar)
        t.blockSignals(False)

        fs = self.fc_stats
        fs["segs"].setText("{:,}".format(len(self.fc_features)) if stats else "—")
        fs["miles"].setText("{:,.1f}".format(sum(v[1] for v in stats.values())) if stats else "—")
        fs["classes"].setText(str(len(stats)) if stats else "—")
        if stats:
            top = max(stats.items(), key=lambda kv: kv[1][1])[0]
            fs["top"].setText(FC_CLASSES[top][0].replace("Other ", ""))
            fs["top"].setStyleSheet("color: rgb(%d,%d,%d);" % FC_CLASSES[top][1])
        else:
            fs["top"].setText("—")
            fs["top"].setStyleSheet("")
        self._fc_update_plot_btn()

    def _populate_vol(self):
        t = self.vol_table
        t.setSortingEnabled(False)
        t.clearSelection()
        t.setRowCount(0)
        t.setRowCount(len(self.vol_features))
        miles = vmt = 0.0
        peak = 0

        def num(v, fmt):
            it = QtWidgets.QTableWidgetItem()
            if v is None:
                it.setText("—")
                it.setData(Qt.UserRole + 2, -1.0)
            else:
                it.setData(Qt.DisplayRole, float(fmt % v))
            it.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            return it

        for r, f in enumerate(self.vol_features):
            a = f.get("attributes") or {}
            adt = a.get("ADT") or 0
            ci = vol_class(adt)
            f["_vc"] = ci
            mi = vol_miles(f)
            miles += mi
            vmt += adt * mi
            peak = max(peak, adt)
            route = vol_route(a)
            fm = a.get("ROUTE_FROM_MEASURE")
            it = KeyItem(swatch_icon(vol_info(ci)[1], w=14, h=10), route)
            it.setData(Qt.UserRole, r)
            it.setData(Qt.UserRole + 2, (route, fm if fm is not None else 0.0))
            it.setToolTip("%s\n%s · %s" % (a.get("ROUTE_COMMON_NAME") or "", a.get("FROM_JURISDICTION") or "",
                                           a.get("LOC_COMP_DIRECTIONALITY_NAME") or ""))
            t.setItem(r, 0, it)
            t.setItem(r, 1, num(fm, "%.3f"))
            t.setItem(r, 2, num(a.get("ROUTE_TO_MEASURE"), "%.3f"))
            t.setItem(r, 3, num(mi, "%.2f"))
            ad = QtWidgets.QTableWidgetItem()
            ad.setData(Qt.DisplayRole, int(adt))
            ad.setToolTip("ADT quality %s" % (a.get("ADT_QUALITY") or "?"))
            t.setItem(r, 4, ad)
            aawdt = int(a.get("AAWDT") or 0)
            aw = KeyItem("{:,}".format(aawdt) if aawdt else "—")
            aw.setData(Qt.UserRole + 2, aawdt)
            aw.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            t.setItem(r, 5, aw)
            t.setItem(r, 6, num(vol_truck_pct(a), "%.1f"))
            k = a.get("K_FACTOR")
            t.setItem(r, 7, num(k * 100 if k is not None else None, "%.1f"))
            for c, key in ((8, "START_LABEL"), (9, "END_LABEL")):
                lab = QtWidgets.QTableWidgetItem(a.get(key) or "")
                lab.setToolTip(a.get(key) or "")
                t.setItem(r, c, lab)
        t.setSortingEnabled(True)
        t.sortItems(0, Qt.AscendingOrder)
        has = bool(self.vol_features)
        t.setVisible(has)
        self.vol_empty.setVisible(not has)
        if has:
            for c in range(8):
                t.resizeColumnToContents(c)
                t.setColumnWidth(c, min(t.columnWidth(c) + (14 if c == 4 else 4), 170))

        vs = self.vol_stats
        vs["segs"].setText("{:,}".format(len(self.vol_features)) if has else "—")
        vs["miles"].setText("{:,.1f}".format(miles) if has else "—")
        vs["peak"].setText("{:,}".format(peak) if peak else "—")
        vs["peak"].setStyleSheet("color: rgb(%d,%d,%d);" % vol_info(vol_class(peak))[1] if peak else "")
        avg = int(round(vmt / miles, -1)) if miles else 0
        vs["avg"].setText("{:,}".format(avg) if avg else "—")
        vs["vmt"].setText("{:,.0f}".format(vmt) if vmt else "—")
        counts = {}
        for f in self.vol_features:
            counts[f["_vc"]] = counts.get(f["_vc"], 0) + 1
        for ci, ch in self.vol_chips.items():
            ch.setToolTip("ADT %s  ·  %d segments" % (vol_info(ci)[0], counts.get(ci, 0)))
            ch.setVisible(not has or ci in counts or ci >= 0)
        self._apply_vol_filter()

    def _vol_rows(self):
        """Feature indices of the rows currently shown in the volume table."""
        t = self.vol_table
        return [t.item(r, 0).data(Qt.UserRole) for r in range(t.rowCount())
                if not t.isRowHidden(r) and t.item(r, 0)]

    def _apply_vol_filter(self):
        if not hasattr(self, "vol_table"):
            return
        t = self.vol_table
        text = self.vol_filter.text().strip().lower()
        off = {ci for ci, ch in self.vol_chips.items() if not ch.isChecked()}
        for r in range(t.rowCount()):
            it = t.item(r, 0)
            if it is None:
                continue
            f = self.vol_features[it.data(Qt.UserRole)]
            hit = f.get("_vc") not in off
            if hit and text:
                hit = any(text in (t.item(r, c).text() or "").lower() for c in (0, 8, 9) if t.item(r, c))
            t.setRowHidden(r, not hit)
        n = len(self._vol_rows())
        self.vol_count.setText("Showing %s of %s segments  ·  sorted by route & milepost" % (
            "{:,}".format(n), "{:,}".format(len(self.vol_features))) if self.vol_features else "")
        self.vol_plot_btn.setText("Plot shown (%s)" % "{:,}".format(n) if self.vol_features else "Plot shown")
        self.vol_plot_btn.setEnabled(n > 0 and self.worker is None)

    def _vol_selection_changed(self):
        rows = self.vol_table.selectionModel().selectedRows()
        self.vol_plot_sel_btn.setEnabled(bool(rows) and self.worker is None)
        self.vol_plot_sel_btn.setText("Plot selected (%d)" % len(rows) if rows else "Plot selected")

    def _fc_item_changed(self, item):
        if item.column() != 0:
            return
        cid = item.data(Qt.UserRole)
        if item.checkState() == Qt.Checked:
            self.fc_unchecked.discard(cid)
        else:
            self.fc_unchecked.add(cid)
        self._fc_update_plot_btn()

    def _fc_check_all(self, on):
        self.fc_unchecked = set() if on else set(FC_CLASSES)
        self._populate_fc()

    def _fc_update_plot_btn(self):
        n = sum(1 for f in self.fc_features if f.get("_cid") not in self.fc_unchecked)
        self.fc_plot_btn.setText("Plot checked classes (%s)" % "{:,}".format(n) if self.fc_features
                                 else "Plot checked classes")
        self.fc_plot_btn.setEnabled(n > 0 and self.worker is None)

    def _apply_filter(self, text):
        text = (text or "").lower()
        for r in range(self.table.rowCount()):
            hit = not text or any(text in (self.table.item(r, c).text() or "").lower()
                                  for c in range(self.table.columnCount()) if self.table.item(r, c))
            self.table.setRowHidden(r, not hit)

    def _selection_changed(self):
        rows = self.table.selectionModel().selectedRows()
        self.plot_sel_btn.setEnabled(bool(rows))
        self.plot_sel_btn.setText("Plot selected (%d)" % len(rows) if rows else "Plot selected")

    # ----------------------------------------------------------------- plot
    def _options(self):
        return {
            "sign_width": self.sign_w.value(),
            "color_by_speed": self.color_mode.currentIndex() == 1,
            "line_weight": self.line_w.value(),
            "level_prefix": self.level_prefix.text(),
            "start_signs": self.t_start.isChecked(),
            "end_signs": self.t_end.isChecked(),
            "draw_lines": self.t_lines.isChecked(),
            "skip_end_at_start": self.t_skip.isChecked(),
            "stagger": self.t_stagger.isChecked(),
            "labels": self.t_labels.isChecked(),
        }

    def _fc_options(self):
        return {
            "level_prefix": self.fc_prefix.text(),
            "weight_by_class": self.fc_weight_by_class.isChecked(),
            "weight_offset": 0,
            "line_weight": self.fc_line_w.value(),
            "dash_ramps": self.fc_dash.isChecked(),
            "legend": self.fc_legend.isChecked(),
            "labels": self.fc_labels.isChecked(),
            "text_size": self.fc_text.value(),
        }

    def _run_plot(self, what, feats, make_plotter):
        self._refresh_gcs()
        if self.dgn.gcs is None:
            self._set_status("Assign a GCS to the active model before plotting.", C_ERR)
            return
        if not feats:
            self._set_status("Nothing to plot.", C_WARN)
            return
        self._busy(True)
        self.progress.setRange(0, len(feats))

        def prog(i, n):
            self.progress.setValue(i)
            self._set_status("Plotting %s %d of %d…" % (what, i, n))
            QtWidgets.QApplication.processEvents()

        try:
            self.dgn.begin_tagging()
            plotter = make_plotter()
            n = plotter.plot(feats, prog)
            self.last_plot_ids = plotter.created
            self.undo_btn.setEnabled(bool(self.last_plot_ids))
            zoomed = False
            try:
                zoomed = self.dgn.zoom_to_ids(plotter.created)
            except Exception:  # noqa: BLE001
                pass
            tags = "  ·  %d tagged with %s Item Types" % (self.dgn.tagged, ITEM_LIBRARY)
            if self.dgn.tag_errors:
                tags = "  ·  Item Type warning: %s" % self.dgn.tag_errors[0]
            self._set_status("✓  Plotted %d %s (%d elements)%s%s." % (
                n, what, len(plotter.created), tags, "  ·  view zoomed to result" if zoomed else ""),
                C_WARN if self.dgn.tag_errors else C_OK)
        except Exception as e:  # noqa: BLE001
            self._set_status("⚠  Plot failed: %s" % e, C_ERR)
        finally:
            self._busy(False)
            self._fc_update_plot_btn()

    def _plot(self, selected_only):
        if selected_only:
            idx = sorted({self.table.item(m.row(), 0).data(Qt.UserRole)
                          for m in self.table.selectionModel().selectedRows()})
        else:
            idx = [self.table.item(r, 0).data(Qt.UserRole)
                   for r in range(self.table.rowCount()) if not self.table.isRowHidden(r)]
        self._run_plot("zones", [self.features[i] for i in idx],
                       lambda: SpeedPlotter(self.dgn, self._options()))

    def _plot_fc(self):
        self._run_plot("segments", [f for f in self.fc_features if f.get("_cid") not in self.fc_unchecked],
                       lambda: FcPlotter(self.dgn, self._fc_options()))

    def _vol_options(self):
        return {
            "level_prefix": self.vol_prefix.text(),
            "weight_by_volume": self.vol_weight_by.isChecked(),
            "weight_offset": 0,
            "line_weight": self.vol_line_w.value(),
            "legend": self.vol_legend.isChecked(),
            "labels": self.vol_labels.isChecked(),
            "table": self.vol_table_dgn.isChecked(),
            "text_size": self.vol_text.value(),
            "year": self.vol_year,
        }

    def _plot_vol(self, selected_only):
        t = self.vol_table
        if selected_only:
            idx = sorted({t.item(m.row(), 0).data(Qt.UserRole) for m in t.selectionModel().selectedRows()})
        else:
            idx = self._vol_rows()
        self._run_plot("volume segments", [self.vol_features[i] for i in idx],
                       lambda: VolPlotter(self.dgn, self._vol_options()))

    # ------------------------------------------------------------ mileposts
    def _mp_tab_shown(self, idx):
        if not self.mp_ready or self.tabs.widget(idx) is not self.mp_tab:
            return
        if not self.mp_loaded:
            self.mp_loaded = True
            self.mp_county.lineEdit().setPlaceholderText("Loading counties…")
            self._mp_start(self.mp_client.counties, self._mp_on_counties, self._mp_counties_failed)
        else:
            self._mp_sync_county()

    def _mp_set_busy(self, busy):
        self.mp_busy = busy
        for wd in (self.mp_county, self.mp_road, self.mp_variant):
            wd.setEnabled(not busy)
        self.mp_gen_btn.setEnabled(not busy and self.mp_route is not None)
        self.mp_cancel_btn.setEnabled(busy and not self.mp_committing)
        self.progress.setRange(0, 0 if busy else 1)
        self.progress.setVisible(busy)

    def _mp_start(self, fn, on_done, on_fail=None):
        self.mp_cancel.clear()
        self.mp_job += 1
        job = self.mp_job
        self._mp_set_busy(True)

        def done(res):
            if job == self.mp_job:
                self._mp_set_busy(False)
                on_done(res)

        def fail(msg):
            if job != self.mp_job:
                return
            self._mp_set_busy(False)
            self.mp_report.setPlainText(msg)
            self._set_status("⚠  Mileposts: %s" % (msg.strip().splitlines() or ["stopped"])[-1],
                             C_WARN if self.mp_cancel.is_set() else C_ERR)
            if on_fail:
                on_fail(msg)

        self._lookup(fn, done, fail)

    def _mp_cancel_clicked(self):
        if self.mp_busy and not self.mp_committing:
            self.mp_cancel.set()
            self._set_status("Cancelling – waiting for the current VDOT request to return…", C_WARN)

    def _mp_counties_failed(self, _msg):
        self.mp_loaded = False
        self.mp_county.lineEdit().setPlaceholderText("Counties unavailable – reopen this tab to retry")

    def _mp_on_counties(self, rows):
        self.mp_counties = rows
        cb = self.mp_county
        cb.blockSignals(True)
        cb.clear()
        cb.addItems([c["NAMELSAD"] for c in rows])
        cb.setCurrentIndex(-1)
        cb.setEditText("")
        cb.blockSignals(False)
        cb.lineEdit().setPlaceholderText("Choose a county…  (%d)" % len(rows))
        self._set_status("Loaded %d counties from the VDOT LRS service." % len(rows))
        self.mp_synced = None
        self._mp_sync_county()

    def _mp_follow_search(self):
        """Step 1 changed: follow it if the Mileposts tab is open."""
        if getattr(self, "mp_loaded", False) and self.tabs.currentWidget() is self.mp_tab:
            self._mp_sync_county()

    def _mp_sync_county(self):
        """Pull the county and route chosen in step 1 (Search area) into the Mileposts tab."""
        if not self.mp_counties:
            return
        name = self.current_county()
        names = self._route_choice()[0] or []
        key = (name, tuple(names))
        if not name or key == getattr(self, "mp_synced", None):
            return
        cb = self.mp_county
        i = cb.findText(name, Qt.MatchFixedString)
        if i < 0:
            i = cb.findText(name, Qt.MatchStartsWith)
        if i < 0:
            return
        self.mp_synced = key
        self.mp_synced_index = i
        if i != cb.currentIndex():
            cb.setCurrentIndex(i)      # loads routes, then _mp_pick_search_route
        elif self.mp_groups and not self.mp_busy:
            self._mp_pick_search_route()

    def _mp_pick_search_route(self):
        """Select the LRS road + direction matching step 1's route (prime direction, mainline first)."""
        names = {n.upper() for n in (self._route_choice()[0] or [])}
        if not names or self.mp_county.currentIndex() != getattr(self, "mp_synced_index", -1):
            return
        best = None
        for gi, (key, variants) in enumerate(self.mp_groups):
            for vi, a in enumerate(variants):
                if (a.get("RTE_COMMON_NM") or "").strip().upper() not in names:
                    continue
                d, p = a.get("RTE_DIRECTION_CD"), a.get("RTE_PRIME_DIRECTION_CD")
                rank = (0 if not (d and p and d != p) else 1, 1 if "ramp" in str(key[1]).lower() else 0)
                if best is None or rank < best[0]:
                    best = (rank, gi, vi)
        if best is None:
            self.mp_details.setText("Route %s from step 1 has no LRS route in this county – choose a road."
                                    % "/".join(sorted(names)))
            return
        _, gi, vi = best
        if self.mp_route is not None and self.mp_route is self.mp_groups[gi][1][vi]:
            return
        if self.mp_road.currentIndex() != gi:
            self.mp_road.setCurrentIndex(gi)
        if self.mp_variant.currentIndex() != vi:
            self.mp_variant.setCurrentIndex(vi)

    def _mp_county_row(self):
        i = self.mp_county.currentIndex()
        if i < 0 or i >= len(self.mp_counties):
            raise DataError("Select a county.")
        return self.mp_counties[i]

    def _mp_clear_route(self, keep_roads=False):
        self.mp_route = self.mp_plan = None
        self.mp_begin.clear()
        self.mp_end.clear()
        for cb in ((self.mp_variant,) if keep_roads else (self.mp_road, self.mp_variant)):
            cb.blockSignals(True)
            cb.clear()
            cb.blockSignals(False)
        self.mp_gen_btn.setEnabled(False)

    def _mp_county_changed(self, *_):
        if self.mp_county.currentIndex() < 0:
            return
        self._mp_clear_route()
        county = self._mp_county_row()
        self.mp_details.setText("Loading LRS routes in %s…" % county["NAMELSAD"])
        self._mp_start(lambda: self.mp_client.routes_in_county(county),
                       lambda routes: self._mp_on_routes(county, routes))

    def _mp_on_routes(self, county, routes):
        self.mp_groups = road_groups(routes)
        cb = self.mp_road
        cb.blockSignals(True)
        cb.clear()
        for key, variants in self.mp_groups:
            cb.addItem("%s  ·  %s / %s  (%d LRS variant%s)" % (key[0], key[1], key[2], len(variants),
                                                             "" if len(variants) == 1 else "s"))
        cb.setCurrentIndex(-1)
        cb.blockSignals(False)
        self.mp_details.setText("%d LRS routes cross %s – choose a road." % (len(routes), county["NAMELSAD"]))
        self._set_status("Loaded %d LRS routes in %s." % (len(routes), county["NAMELSAD"]))
        self._mp_pick_search_route()

    @staticmethod
    def _mp_variant_label(a):
        direction, prime = a.get("RTE_DIRECTION_CD"), a.get("RTE_PRIME_DIRECTION_CD")
        note = ("  ·  non-prime (generation blocked)" if direction and prime and direction != prime
                else "  ·  prime direction" if direction and prime else "")
        return "%s  ·  %s  ·  %s  ·  %s%s" % (
            a.get("RTE_COMMON_NM") or "(unnamed)",
            a.get("RTE_SIGNED_DIRECTION_CD") or a.get("RTE_DIRECTION_CD") or "(no direction)",
            a.get("RTE_TYPE_MODIFIER_NM") or "main", a["RTE_NM"], note)

    def _mp_road_changed(self, idx):
        if idx < 0 or idx >= len(self.mp_groups):
            return
        self._mp_clear_route(keep_roads=True)
        self.mp_variants = self.mp_groups[idx][1]
        cb = self.mp_variant
        cb.blockSignals(True)
        cb.addItems([self._mp_variant_label(a) for a in self.mp_variants])
        cb.setCurrentIndex(-1)
        cb.blockSignals(False)
        self.mp_details.setText("Choose a direction / exact LRS route. Routes sharing a number are not merged.")
        if len(self.mp_variants) == 1:
            cb.setCurrentIndex(0)

    def _mp_variant_changed(self, idx):
        if idx < 0 or idx >= len(self.mp_variants):
            return
        self.mp_route = select_variant(self.mp_variants, self.mp_variants[idx]["RTE_NM"])
        self.mp_plan = None
        self.mp_begin.clear()
        self.mp_end.clear()
        county, route = self._mp_county_row(), self.mp_route
        self.mp_details.setText("Reading calibrated measures for %s…" % route["RTE_NM"])
        self._mp_start(lambda: self.mp_client.prepare(county, route), self._mp_on_preview)

    def _mp_on_preview(self, plan):
        self.mp_plan = plan
        self.mp_begin.setText(self._mp_fmt(plan.begin))
        self.mp_end.setText(self._mp_fmt(plan.end))
        spans = ", ".join("%s–%s" % (self._mp_fmt(a), self._mp_fmt(b)) for a, b in plan.intervals)
        self.mp_details.setText("%s\nMiles inside the county: %s  ·  %d half-mile markers.  "
                                "Gaps stay disconnected." % (self._mp_variant_label(plan.route), spans,
                                                             len(plan.events)))
        self._set_status("Route ready – no DGN edits yet. Adjust options and click Generate mileposts.")
        self.mp_gen_btn.setEnabled(True)

    @staticmethod
    def _mp_fmt(value):
        return "%.3f" % (value if abs(value) >= 5e-4 else 0.0)

    @classmethod
    def _mp_measure(cls, text, endpoint):
        text = text.strip()
        if not text:
            return None
        if endpoint is not None and text == cls._mp_fmt(endpoint):
            return endpoint
        return float(text)

    def _mp_line(self, key):
        lv, btn, wsp = self.mp_lines[key]
        return LineStyle(lv.text(), btn.property("hex"), wsp.value())

    def _mp_generate(self):
        try:
            if self.mp_route is None:
                raise DataError("Select a county, road and direction first.")
            self._refresh_gcs()
            native = Native()
            style = MpStyle(self.mp_width.value(), self.mp_offset.value(), self.mp_text.value(),
                            self.mp_side.currentText(), self._mp_line("road"), self._mp_line("tick"),
                            self.mp_draw_county.isChecked(), self._mp_line("county"),
                            self.mp_coords.isChecked())
            style.validate()
            plan = self.mp_plan
            begin = self._mp_measure(self.mp_begin.text(), plan.begin if plan else None)
            end = self._mp_measure(self.mp_end.text(), plan.end if plan else None)
        except (DataError, ValueError) as e:
            self._set_status("⚠  %s" % e, C_ERR)
            return
        county, route = self._mp_county_row(), self.mp_route
        self._mp_start(lambda: self.mp_client.prepare(county, route, begin, end),
                       lambda plan: self._mp_apply(native, style, plan))

    def _mp_apply(self, native, style, plan):
        self._mp_set_busy(True)
        last = [0.0]

        def prog(text, user_input=True):
            now = time.monotonic()
            if now - last[0] < 0.08:
                return
            last[0] = now
            self._set_status(text)
            QtWidgets.QApplication.processEvents(
                QtCore.QEventLoop.AllEvents if user_input else QtCore.QEventLoop.ExcludeUserInputEvents)

        try:
            check_cancel(self.mp_cancel)
            prepared = native.prepare(plan, style, self.mp_cancel, prog)
            replace = False
            if prepared.previous:
                ans = QtWidgets.QMessageBox.question(
                    self, "Replace previous mileposts?",
                    "Replace %d elements this tool generated earlier for %s / %s?\n\n"
                    "Other counties, routes and unrelated DGN content are not touched."
                    % (len(prepared.previous), plan.county["NAMELSAD"], plan.route["RTE_NM"]))
                if ans != QtWidgets.QMessageBox.Yes:
                    raise Cancelled("Replacement declined – previous mileposts kept, no DGN edits.")
                replace = True
            check_cancel(self.mp_cancel)
            self.mp_committing = True
            self.mp_cancel_btn.setEnabled(False)
            report = native.commit(prepared, replace, lambda t: prog(t, False))
            ids = list(report.get("element_ids") or [])
            self.last_plot_ids = ids
            self.undo_btn.setEnabled(bool(ids))
            zoomed = False
            try:
                zoomed = self.dgn.zoom_to_ids(ids)
            except Exception:  # noqa: BLE001
                pass
            shown = {k: v for k, v in report.items() if k != "element_ids"}
            self.mp_report.setPlainText(json.dumps(shown, indent=2))
            skipped = report["skipped_measure_count"]
            self._set_status("✓  Mileposts: %d markers, %d road lines%s%s%s." % (
                report["markers"], report["road_elements"],
                ", %d replaced" % report["replaced_elements"] if report["replaced_elements"] else "",
                "  ·  %d measures skipped (see report)" % skipped if skipped else "",
                "  ·  view zoomed to result" if zoomed else ""), C_WARN if skipped else C_OK)
        except Cancelled as e:
            self.mp_report.setPlainText(str(e))
            self._set_status(str(e), C_WARN)
        except Exception as e:  # noqa: BLE001
            import traceback
            self.mp_report.setPlainText(traceback.format_exc())
            self._set_status("⚠  Milepost generation stopped: %s" % str(e).splitlines()[0], C_ERR)
        finally:
            self.mp_committing = False
            self._mp_set_busy(False)

    def _remove_last(self):
        if not self.last_plot_ids:
            return
        n = self.dgn.delete_ids(self.last_plot_ids)
        self.last_plot_ids = []
        self.undo_btn.setEnabled(False)
        self._set_status("Removed %d elements from the last plot." % n, C_OK)

    def closeEvent(self, e):
        if getattr(self, "mp_committing", False):
            e.ignore()
            return
        if hasattr(self, "mp_cancel"):
            self.mp_cancel.set()
        if self.worker:
            self.worker.cancel()
            self.worker.wait(3000)
        for w in list(self.lookups):
            w.wait(2000)
        super().closeEvent(e)


# --------------------------------------------------------------------------- #
# Entry point (MicroStation-friendly Qt loop)
# --------------------------------------------------------------------------- #
def main():
    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(sys.argv or ["VDOT"])
    win = SpeedLimitWindow()
    win.show()
    loop = QtCore.QEventLoop()
    while win.isVisible():
        loop.processEvents()
        PyCadInputQueue.PythonMainLoop()
        time.sleep(0.001)
    return app


if __name__ == "__main__":
    main()
