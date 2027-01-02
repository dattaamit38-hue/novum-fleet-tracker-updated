"""Build the fleet map (fleet_map.html) with the schedule taken from the IMOS Vessel Position Report.

Usage:  python3 build_imos.py [path/to/IMOS_Vessel_Position_Report.xls]

What comes from where:
  * Port calls, arrival/departure times, cargo references, agents and ROB: the IMOS export
    (data/IMOS_Vessel_Position_Report.xls). It is an HTML (MIME) file with an .xls name, not a real workbook.
    Dates shown in bold in IMOS are actuals; the rest are estimates.
  * Vessel particulars, SIRE dates, charter dates and the Signal AIS track: base.html, a copy of the original
    Novum Fleet Tracker's index.html (built from positions.xlsx and the Signal export), since IMOS doesn't carry them.
  * Ports, sea routes and helpers: build.py.

Needs: pip install beautifulsoup4 lxml openpyxl
"""
import json, math, re, sys, datetime as dt
from pathlib import Path
from bs4 import BeautifulSoup

import build as B

HERE = Path(__file__).parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "data" / "IMOS_Vessel_Position_Report.xls"
BASE_HTML = HERE / "base.html"    # last build of the original tracker: particulars, SIRE, charter and Signal AIS

VESSELS = ["ASOPOS", "VALLE BIANCA", "VALVERDE", "XANTHOS", "VICTORY", "HIGH CHALLENGE", "ATA VOYAGER", "MONARCA 1"]

# Ships not in the IMOS report: shown with live AIS only (no schedule). Particulars from public ship registers
# (Maritime Optima / MagicPort, Nov 2026); DWT in thousands of MT, LOA and beam in metres.
# Schedules for these come from their Signal AIS export (data/signal_added_vessels.xlsx): the latest Signal position,
# then the AIS destination and ETA where the ship reports one. DWT from Signal.
SIGNAL_ADDED = HERE / "data" / "signal_added_vessels.xlsx"
EXTRA = [
    dict(name="BOM DIA", imo="9390173", mmsi="636014423", flag="Liberia", year=2009, dwt=110.0, loa=248, beam=44,
         type="Aframax tanker",
         # 10 Dec (operations update): NOR Cardón 05 Dec; ETB 10 Dec PM; loading from 10 Dec LPM; for Texas City.
         # No ETS or Texas City ETA given: ETS assumed about 2½ days after loading starts, ETA at 12 kn (both est.).
         # Cargo details stay in the internal page only.
         status='At anchor in the Mississippi near St. Charles since 20 Dec 23:30; all fast Dock 4, St. Charles, 1 Jan 13:24 after waiting at anchor since 20 Dec; discharging, ETC 2 Jan 23:00 (master), sailing about 3 Jan 02:00 (est.)',
         current="Alongside Dock 4, St. Charles, discharging",
         stops=[dict(port="Delaware", arr=None, dep=None, act="Port call", voy="", tbc=True,
                     note='Signal AIS 29 Nov: stopped in the Delaware River; departure time not reported'),
                dict(port="PuntaCardon", arr="2026-12-05T12:00", etb="2026-12-10T16:00", dep="2026-12-15T04:00", est_dep=True,
                     act="Load", voy="26DPP170", tbc=True,
                     note='NOR 05 Dec; berthed 10 Dec PM; loading completed 14 Dec 07:48; sailed 15 Dec early (shown 04:00, est.)'),
                dict(port="StCharles", arr="2026-12-20T23:30", etb="2027-01-01T13:24", dep="2027-01-03T02:00", est_dep=True, act="Discharge", voy="26DPP170", tbc=False,
                     note='Discharge. NOR at SW Pass 20 Dec 09:00; at the river anchorage since 20 Dec 23:30. All fast Dock 4 on 1 Jan 13:24; discharging since 19:30; master ETC 2 Jan 23:00 incl. stripping, so sailing about 3 Jan 02:00 (est.).')]),
    dict(name="MONTE TAMARO", imo="9393096", mmsi="636026194", flag="Liberia", year=2009, dwt=75.0, loa=229, beam=33,
         type="Panamax (LR1) tanker",
         # 10 Dec (operations update): all fast Punta Cardón 06 Dec AM, loaded 06-08 Dec, sailed 10 Dec 01:30 LT,
         # ETA Texas City 16 Dec. Cargo details stay in the internal page only.
         status='Discharged at Texas City (completed 20 Dec 08:00); left the berth 12:18 and anchored at Bolivar Roads 13:42; next orders not yet in emails',
         current='At anchor, Bolivar Roads (Galveston), awaiting orders',
         stops=[dict(port="Jose", arr=None, dep="2026-12-02T16:00", act="Discharge", voy="", tbc=False,
                     note='Discharged at Jose Terminal; sailed 02 Dec 16:00'),
                dict(port="PuntaCardon", arr="2026-12-03T21:00", etb="2026-12-06T08:00", dep="2026-12-10T01:30", act="Load",
                     voy="26DPP154", tbc=False,
                     note='Arrived 03 Dec 21:00; all fast 06 Dec AM; loaded 06–08 Dec; sailed 10 Dec 01:30'),
                dict(port="TexasCity", arr="2026-12-16T10:42", etb="2026-12-17T18:18", dep="2026-12-20T12:18", act="Discharge", voy="26DPP154", tbc=True,
                     note='Arrived 16 Dec 09:30, NOR tendered. All fast 17 Dec 18:18; discharged 18 Dec 18:48 to 20 Dec 08:00; unberthed 12:18; anchored Bolivar Roads 13:42 awaiting orders.')]),
    dict(name="PRIMA N", imo="9272735", mmsi="256585000", flag="Malta", year=2003, dwt=8.5, loa=118, beam=18.83,
         type="Oil/chemical tanker (8,500 DWT)",
         # Delivered to Novum 28 Dec 2026 18:30 GMT at 28 47.1 N / 021 08.9 W (Amit, 29 Dec; master's delivery statement).
         status='Delivered to Novum 28 Dec 18:30 GMT off the Canaries; ETA St. Croix 5 Jan AM for USCG inspection, then Georgetown, Guyana to discharge (TBC).',
         current="At sea, Atlantic, to St. Croix",
         stops=[dict(port="PrimaNDelivery", arr="2026-12-28T18:30", dep="2026-12-28T18:30", act="Transit", voy="", tbc=False,
                     note='Delivered to Novum 28 Dec 18:30 GMT at 28°47.1N / 021°08.9W, three days out of Algeciras.'),
                dict(port="StCroix", arr="2027-01-05T08:00", dep="2027-01-07T08:00", est_dep=True, act="Load", voy="", tbc=True,
                     note='ETA 5 Jan AM; USCG inspection, then load (TBC). About 2 days in port assumed.'),
                dict(port="Georgetown", arr=None, dep=None, act="Discharge", voy="", tbc=True,
                     note='Discharge; arrival worked out from the St. Croix sailing (est.).')]),
]

# ----------------------------------------------------------------------------- ports and routes IMOS adds
B.PORTS.update({
    "Delaware":    ("Delaware River (Marcus Hook), US", 39.81, -75.40),
    "PuntaCardon": ("Punta Cardón, VE", 11.62, -70.22),
    "Jose":        ("Jose Terminal, VE", 10.11, -64.85),
    "TexasCity":   ("Texas City, TX", 29.37, -94.89),
    "TTSTSN":      ("STS north of Trinidad", 11.26, -61.53),
    "Galveston":   ("Galveston, TX", 29.31, -94.79),
    "Antigua":     ("St. John's, Antigua", 17.125, -61.86),
    "SanJuan":     ("San Juan, PR", 18.47, -66.11),
    "StEustatius": ("St. Eustatius", 17.48, -62.98),
    "Cristobal":   ("Cristóbal (Panama Canal), PA", 9.36, -79.91),
    "Balboa":      ("Balboa (Panama Canal), PA", 8.95, -79.57),
    "Kingston": ("Kingston, JM", 17.95, -76.82),
    "StJames":  ("St. James, LA", 30.03, -90.85),
    "Dalian":   ("Dalian, CN", 38.93, 121.65 - 360),
    "BarcelonaAnch": ("Barcelona anchorage, ES", 41.28, 2.24),
    "Skikda":   ("Skikda, DZ", 36.9, 6.92),
    "Aguirre":  ("Aguirre (Jobos Bay), PR", 17.95, -66.22),
    "PuertoLaCruz": ("Puerto La Cruz, VE", 10.23, -64.63),
    "ElPalito": ("El Palito, VE", 10.48, -68.10),
    "DockSud":  ("Dock Sud (Buenos Aires), AR", -34.645, -58.345),
    "PrimaNDelivery": ("Delivery position, west of the Canaries", 28.785, -21.148),
})
IMOS_PORT = {
    "ST CROIX": "StCroix", "TRINIDAD OFFSHORE": "TTSTS", "GEORGETOWN": "Georgetown", "GEORGETOWN (GUYANA)": "Georgetown",
    "PORT OF SPAIN": "PortOfSpain", "GUAYANILLA": "Guayanilla", "NEW YORK": "NYH", "ROTTERDAM": "Rotterdam",
    "ITACOATIARA": "Itacoatiara", "BARRA NORTE": "BarraNorte", "MANAUS": "Manaus", "BAYOVAR": "Bayovar",
    "DONGYING": "Dongying", "PORT ARTHUR (TEXAS)": "PortArthur", "ST JAMES": "StJames", "PALENQUE": "Palenque",
    "KINGSTON (JAMAICA)": "Kingston", "VALENCIA": "Valencia", "BARCELONA": "Barcelona", "NEDERLAND": "Nederland",
}
# IMOS port function -> activity names the page knows (Load, Discharge, STS, Transit, Port call)
FUNC = {"L": "Load", "D": "Discharge", "I": "Transit", "W": "Port call", "O": "Port call", "Y": "Port call"}
FUNC_NAME = {"L": "Loading", "D": "Discharging", "I": "Transit", "W": "Waiting", "O": "Other", "Y": "Delivery"}

PA_SWP = [(29.87, -93.93), (29.68, -93.85), (29.0, -92.5), (28.6, -90.5), (28.75, -89.6), (28.88, -89.45)]
MISS_SJ = B.MISS + [(30.0, -90.5), (30.03, -90.85)]                       # SW Pass -> St. James
KIN_YUC = [(17.95, -76.82), (17.85, -76.85), (17.6, -77.4), (18.0, -78.7), (19.0, -82.0), (20.0, -84.5),
           (21.8, -85.6), (24.0, -86.5)]
GEO_STX = [(6.81, -58.16), (6.85, -58.17), (7.2, -58.2), (8.5, -58.6), (10.9, -59.6), (11.6, -60.3),
           (11.85, -61.4), (11.9, -62.2), (14.5, -63.5), (16.5, -64.3), (17.69, -64.74)]
GEO_POS2 = [(6.81, -58.16)] + B.GEO_POS[1:]
B.ROUTES.update({
    ("Barcelona", "BarcelonaAnch"): [(41.34, 2.16), (41.31, 2.2), (41.28, 2.24)],
    ("BarcelonaAnch", "Skikda"): [(41.28, 2.24), (40.6, 3.3), (39.5, 4.8), (37.8, 6.3), (37.0, 6.85), (36.9, 6.92)],
    ("TTSTS", "PortOfSpain"): B.rev(B.POS_STS),
    # STS north of Trinidad (Signal, 04 Dec): the first point is replaced by where each ship's NE drift ends
    ("TTSTSN", "Georgetown"): [(11.26, -61.53), (10.5, -59.8)] + B.STS_GEO[B.STS_GEO.index((10.5, -59.8)) + 1:],
    ("TTSTSN", "PortOfSpain"): [(11.26, -61.53), (10.85, -61.6), (10.70, -61.82), (10.62, -61.72), (10.65, -61.52)],
    ("StCroix", "TTSTSN"): [(17.69, -64.74), (16.0, -63.6), (13.5, -62.3), (12.0, -61.8), (11.26, -61.53)],
    ("PortOfSpain", "TTSTSN"): [(10.65, -61.52), (10.62, -61.72), (10.70, -61.82), (10.85, -61.6), (11.05, -61.55), (11.26, -61.53)],
    ("TTSTS", "TTSTSN"): [(10.55, -61.72), (10.62, -61.72), (10.70, -61.82), (10.85, -61.6), (11.05, -61.55), (11.26, -61.53)],
    ("PortOfSpain", "Georgetown"): B.rev(GEO_POS2),
    ("Georgetown", "PortOfSpain"): GEO_POS2,
    # Atlantic side through the St. Lucia Channel (Ata Voyager's reported track, noon report 10 Dec)
    ("Georgetown", "StCroix"): [(6.81, -58.16), (8.5, -58.6), (10.5, -59.4), (11.5, -59.49), (13.6, -60.6),
                                (14.25, -61.0), (15.5, -62.8), (17.4, -64.5), (17.69, -64.74)],
    ("Itacoatiara", "BarraNorte"): B.AMAZON_ITA,
    ("BarraNorte", "Manaus"): B.rev(B.AMAZON),
    ("BarraNorte", "Guayanilla"): B.join(B.GUIANA, B.GATE, B.CARIB_TO_GUAY),
    ("PortArthur", "StJames"): B.join(PA_SWP, MISS_SJ),
    ("StJames", "Palenque"): B.join(B.rev(MISS_SJ), B.SWP_TO_PAL),
    ("Kingston", "PortArthur"): B.join(KIN_YUC, B.rev(B.GULF_PA)),
    # Delaware River -> Delaware Bay -> offshore -> Mona Passage -> Paraguaná
    ("Delaware", "PuntaCardon"): [(39.81, -75.40), (39.58, -75.55), (39.35, -75.45), (39.0, -75.15), (38.8, -75.0),
                                  (38.5, -74.6), (35.5, -73.2), (28.0, -70.5), (21.0, -68.4), (18.7, -67.9),
                                  (18.0, -68.1), (15.0, -69.2), (12.6, -70.0), (11.9, -70.15), (11.62, -70.22)],
    # Guayanilla -> round the west end of Puerto Rico -> San Juan; San Juan -> New York
    ("Guayanilla", "SanJuan"): [(17.98, -66.77), (17.9, -67.0), (17.95, -67.35), (18.3, -67.5), (18.62, -67.3),
                                (18.6, -66.6), (18.5, -66.2), (18.47, -66.11)],
    ("SanJuan", "NYH"): [(18.47, -66.11), (18.75, -66.3), (20.0, -68.3)] + B.GUAY_NYH[B.GUAY_NYH.index((20.0, -68.3)) + 1:],
    # Guayanilla -> south of Vieques, between St. Croix and St. Thomas -> St. Eustatius -> Panama Canal
    # Palenque -> Yucatan Channel -> Galveston; Galveston -> Caribbean -> Amazon bar
    ("Palenque", "Galveston"): B.rev(B.SWP_TO_PAL)[:B.rev(B.SWP_TO_PAL).index((24.0, -86.5)) + 1]
                               + [(26.5, -91.0), (28.8, -94.2), (29.3, -94.65), (29.31, -94.79)],
    ("Galveston", "BarraNorte"): [(29.31, -94.79), (29.3, -94.65), (28.8, -94.2), (26.5, -91.0)]
                                 + B.join(B.rev(B.CARIB_TO_YUC), B.rev(B.GATE), B.rev(B.GUIANA)),
    # St. Croix -> west of Grenada -> north of Tobago -> Georgetown
    ("StCroix", "Georgetown"): [(17.69, -64.74), (16.0, -63.6), (13.5, -62.3), (12.0, -62.05), (11.8, -61.9),
                                (11.7, -61.2), (11.4, -60.3), (10.9, -59.6), (8.5, -58.6), (7.2, -58.2),
                                (6.85, -58.17), (6.81, -58.16)],
    # Georgetown -> east of Barbados and the Windwards -> Antigua
    ("Georgetown", "VreedEnHoop"): [(6.81, -58.16), (6.81, -58.19)],
    ("VreedEnHoop", "Georgetown"): [(6.81, -58.19), (6.81, -58.16)],
    ("Dongying", "Dalian"): [(38.07, 118.98 - 360), (38.3, 119.6 - 360), (38.6, 120.6 - 360), (38.8, 121.3 - 360),
                             (38.93, 121.65 - 360)],
    ("Manaus", "Guayanilla"): B.join(B.AMAZON, B.GUIANA, B.GATE, B.CARIB_TO_GUAY),
    ("Manaus", "BarraNorte"): B.AMAZON,
    # Monarca 1, 15 Dec: Georgetown -> south of Grenada (her 14 Dec noon position) -> Guayanilla; then along the south coast to Aguirre
    ("Georgetown", "Guayanilla"): [(6.81, -58.16), (6.85, -58.17), (7.2, -58.2), (8.5, -58.6), (10.4, -60.3), (11.39, -61.65),
                                   (14.5, -64.0), (16.8, -65.8), (17.98, -66.77)],
    ("Guayanilla", "Aguirre"): [(17.98, -66.77), (17.92, -66.7), (17.88, -66.45), (17.9, -66.27), (17.95, -66.22)],
    # St. Croix -> south of Saba and St. Eustatius, north of St. Kitts and Nevis -> St. John's, Antigua
    ("StCroix", "Antigua"): [(17.69, -64.74), (17.45, -63.5), (17.55, -62.4), (17.2, -61.95), (17.125, -61.86)],
    ("VreedEnHoop", "Antigua"): [(6.81, -58.19), (6.85, -58.17), (7.2, -58.2), (8.5, -58.6), (10.5, -59.5),
                                 (14.5, -60.6), (15.5, -60.6), (16.5, -60.8), (16.88, -61.6), (16.95, -61.95),
                                 (17.125, -61.86)],
    ("Georgetown", "Antigua"): [(6.81, -58.16), (6.85, -58.17), (7.2, -58.2), (8.5, -58.6), (10.5, -59.5),
                                (14.5, -60.6), (15.5, -60.6), (16.5, -60.8), (16.88, -61.6), (16.95, -61.95),
                                (17.125, -61.86)],
    ("Antigua", "Georgetown"): [(17.125, -61.86), (16.95, -61.95), (16.88, -61.6), (16.5, -60.8), (15.5, -60.6),
                                (14.5, -60.6), (10.5, -59.5), (8.5, -58.6), (7.2, -58.2), (6.85, -58.17), (6.81, -58.16)],
    ("PortArthur", "Manaus"): B.join(B.ROUTES[("PortArthur", "BarraNorte")], B.rev(B.AMAZON)),
    ("SanJuan", "StEustatius"): [(18.47, -66.11), (18.6, -66.0), (18.65, -65.3), (18.95, -64.6), (18.85, -64.0),
                                 (17.75, -63.6), (17.4, -63.15), (17.48, -62.98)],
    ("Guayanilla", "StEustatius"): [(17.98, -66.77), (17.85, -65.6), (18.0, -64.9), (17.95, -64.0), (17.45, -63.2),
                                    (17.48, -62.98)],
    ("Guayanilla", "Antigua"): [(17.98, -66.77), (17.92, -66.7), (17.88, -66.45), (17.9, -65.9), (18.0, -65.0), (17.9, -64.3),
                                (17.45, -63.5), (17.55, -62.4), (17.2, -61.95), (17.125, -61.86)],
    ("Aguirre", "Antigua"): [(17.95, -66.22), (17.9, -65.9), (18.0, -65.0), (17.9, -64.3), (17.45, -63.5), (17.55, -62.4),
                             (17.2, -61.95), (17.125, -61.86)],
    ("StEustatius", "Cristobal"): [(17.48, -62.98), (17.0, -63.5), (15.0, -68.0), (13.0, -74.0), (11.0, -78.0),
                                   (9.6, -79.85), (9.36, -79.91)],
    ("Cristobal", "Balboa"): [(9.36, -79.91), (9.27, -79.92), (9.12, -79.73), (9.0, -79.6), (8.95, -79.57)],
    # Jose -> along the Venezuelan coast, south of Bonaire and Curacao, round Cabo San Roman -> Punta Cardon
    # Gulf of Venezuela -> south of Jamaica -> Yucatán Channel -> Texas City
    # Bom Dia, 15 Dec: Punta Cardón -> Yucatán Channel -> SW Pass -> up the Mississippi to St. Charles
    ("PuntaCardon", "StCharles"): B.join([(11.62, -70.22), (11.9, -70.35), (12.6, -71.0), (14.5, -73.0), (17.0, -79.5),
                                          (20.0, -84.5), (21.8, -85.6), (24.0, -86.5), (27.0, -88.6), (28.6, -89.3), (28.88, -89.45)], B.MISS),
    ("PuntaCardon", "TexasCity"): [(11.62, -70.22), (11.9, -70.35), (12.6, -71.0), (14.5, -73.0), (17.0, -79.5),
                                   (20.0, -84.5), (21.8, -85.6), (24.0, -86.5), (26.5, -91.0), (28.8, -94.2),
                                   (29.3, -94.7), (29.37, -94.89)],
    # next voyages (ops update 28 Dec)
    ("Guayanilla", "PuertoLaCruz"): [(17.98, -66.77), (17.8, -66.8), (15.0, -66.0), (12.0, -65.0), (10.6, -64.75), (10.23, -64.63)],
    ("SanJuan", "ElPalito"): [(18.47, -66.11), (18.5, -66.2), (18.6, -66.6), (18.62, -67.3), (18.3, -67.5), (17.95, -67.6),
                              (15.0, -67.7), (12.5, -67.8), (11.5, -68.0), (10.6, -68.05), (10.48, -68.10)],
    # Balboa -> down the Pacific coast -> Strait of Magellan -> Patagonia -> River Plate -> Dock Sud
    ("Balboa", "DockSud"): [(8.95, -79.57), (8.3, -79.4), (7.2, -79.6), (5.0, -80.5), (0.0, -82.0), (-5.0, -82.2),
                            (-12.0, -79.5), (-20.0, -74.0), (-30.0, -74.0), (-40.0, -76.0), (-48.0, -76.5), (-52.4, -76.0),
                            (-52.65, -74.9), (-52.95, -73.6), (-53.4, -72.6), (-53.85, -71.9), (-53.75, -71.0), (-53.15, -70.85),
                            (-52.85, -70.45), (-52.55, -69.6), (-52.4, -68.8), (-52.3, -68.1), (-50.0, -66.5), (-45.0, -63.5),
                            (-42.0, -62.0), (-38.5, -57.0), (-35.6, -55.9), (-35.15, -56.25), (-34.9, -57.3), (-34.75, -57.9),
                            (-34.645, -58.345)],
    # Prima N: delivery position -> Atlantic -> Anegada Passage -> round the east end of St. Croix
    ("PrimaNDelivery", "StCroix"): [(28.785, -21.148), (24.0, -40.0), (19.2, -60.5), (18.3, -63.8), (17.6, -64.4), (17.69, -64.74)],
    ("SanJuan", "PuertoLaCruz"): [(18.47, -66.11), (18.5, -66.2), (18.6, -66.6), (18.62, -67.3), (18.3, -67.5), (17.95, -67.6),
                                  (15.0, -66.8), (12.0, -65.0), (10.6, -64.75), (10.23, -64.63)],
    # Guayanilla -> south of Hispaniola and Jamaica -> Yucatan Channel -> Gulf of Mexico -> Galveston
    ("Guayanilla", "Galveston"): [(17.98, -66.77), (17.8, -67.2), (17.2, -69.0), (16.9, -72.0), (17.2, -74.5), (17.0, -77.0),
                                  (18.0, -81.0), (19.8, -84.8), (21.6, -85.9), (24.0, -88.0), (27.5, -93.0), (29.1, -94.5), (29.31, -94.79)],
    ("PuertoLaCruz", "StCharles"): B.join([(10.23, -64.63), (10.6, -64.75), (11.6, -65.6), (13.5, -70.0), (16.5, -78.0),
                                           (20.0, -84.5), (21.8, -85.6), (24.0, -86.5), (27.0, -88.6), (28.6, -89.3), (28.88, -89.45)], B.MISS),
    ("Jose", "PuntaCardon"): [(10.11, -64.85), (10.4, -64.95), (10.6, -65.6), (10.9, -66.6), (11.0, -67.5),
                              (11.3, -68.3), (11.75, -68.9), (12.0, -69.4), (12.35, -69.9), (12.3, -70.25),
                              (11.9, -70.35), (11.62, -70.22)],
})


# ----------------------------------------------------------------------------- position list itineraries
# Novum position list (data/positions.xlsx, "Remarks" column). Where a vessel is listed here, these calls replace
# the IMOS ones ahead of the report; the IMOS origin (last port sailed) is kept. Times are local time as written:
# AM=08:00, PM=16:00, LPM=18:00, EAM=04:00, Noon=12:00. "(IMOS)" marks a time the list doesn't give, taken from IMOS.
# arr/dep None: worked out at 12 kn from the next/previous call.
POSLIST_DATE = "21 Dec 2026"
POSLIST = {
    "ASOPOS": [
        dict(port="Guayanilla", arr="2026-12-05T18:00", dep="2026-12-08T08:00", act="Discharge",
             voy="26DPP141", tbc=False, note='Discharge; ETA worked out from the New York sailing (TBC); about 2 days in port assumed. No San Juan call.'),
        dict(port="NYH", arr="2026-12-13T18:36", etb="2026-12-23T07:48", dep="2026-12-28T10:30", act="Load", voy="26DPP165", tbc=False,
             note='Loaded at Bayonne 23–27 Dec after terminal holds and a top-up; left the berth 27 Dec 09:42 and waited off Ambrose for a low-pressure system to pass; sailed New York 28 Dec 10:30.'),
        dict(port="Guayanilla", arr="2027-01-02T22:00", dep=None, act="Discharge", voy="26DPP165", tbc=True,
             note='Discharge; ETA pilot station 2 Jan 22:00 (master 24 h notice, agent, wsnp); about 2 days in port assumed. No San Juan call.'),
        dict(port="Galveston", arr="2027-01-12T12:00", dep="2027-01-15T12:00", est_dep=True, act="Load", voy="26DPP178", tbc=True,
             note='Next voyage (26DPP178), pending acceptance: load; planning ETA 12 Jan, ETS 15 Jan (operator, TBC); then Manaus to discharge.'),
        dict(port="BarraNorte", arr="2027-01-27T08:00", dep=None, act="Transit", voy="26DPP178", tbc=True,
             note='Amazon bar inbound; planning ETA 27 Jan (TBC), subject to tidal window.'),
        dict(port="Manaus", arr="2027-01-30T16:00", dep=None, act="Discharge", voy="26DPP178", tbc=True,
             note='Discharge; ETA about 30 Jan (est., about 3 days up-river); then tank cleaning and a back-load here planned (TBC).')],
    "VALLE BIANCA": [
        dict(port="BarraNorte", arr="2026-12-05T04:32", dep="2026-12-05T10:32", act="Transit", voy="26DPP132", tbc=False,
             note='Amazon bar outbound 05 Dec'),
        dict(port="Guayanilla", arr="2026-12-10T10:00", etb="2026-12-11T12:00", dep="2026-12-13T08:00", act="Discharge",
             voy="26DPP132", tbc=False, note='All fast berth 4 11 Dec 10:36; discharge completed 12 Dec 17:36; bunkered; sailed 13 Dec'),
        dict(port="SanJuan", arr="2026-12-13T20:24", etb="2026-12-14T12:00", dep="2026-12-16T14:00", act="Discharge", voy="26DPP132", tbc=False,
             note='All fast Pier D 14 Dec 12:30 (delayed by daylight-only pilotage); discharge completed 16 Dec 01:12; bunkered; sailed 16 Dec 14:00'),
        dict(port="StEustatius", arr="2026-12-17T08:36", dep="2026-12-19T12:00", act="Load", voy="26DPP173", tbc=True,
             note='Load (26DPP173), commingled with cargo on board. All fast Jetty 2, 17 Dec 15:18. Loaded 18 Dec 01:42 to 19 Dec 17:12; waited at anchor overnight; sailed 20 Dec 08:12.'),
        dict(port="Cristobal", arr="2026-12-24T06:55", dep="2026-12-27T13:06", est_dep=False, act="Transit", voy="26DPP173", tbc=False,
             note='Southbound Panama Canal transit; arrived 24 Dec 06:55, anchored 08:00; cargo resampled here. Transit 27 Dec 13:06–23:54.'),
        dict(port="Balboa", arr="2026-12-28T00:06", etb="2026-12-28T01:42", dep="2026-12-31T17:30", act="Discharge", voy="26DPP173", tbc=False,
             note='Discharge; all fast berth 1 South 28 Dec 01:42; discharged 28 Dec 06:12 to 30 Dec 23:48 with shore-requested stops. Left the berth 31 Dec 06:54; bunkered at the anchorage 11:36–15:12; anchor up 17:00, sea passage from 17:30 (master).'),
        dict(port="DockSud", arr="2027-01-18T17:00", dep=None, act="Load", voy="26DPP183", tbc=True,
             note='Next voyage (26DPP183), load, pending acceptance: via the Strait of Magellan at 12.5 kn: Magellan pilot 13 Jan 09:00, Recalada pilot 18 Jan 17:00 (master, wsnp); about 2 days in port assumed (TBC).')],
    "VALVERDE": [
        dict(port="Dongying", arr="2026-12-29T08:00", etb="2026-12-29T10:24", dep="2027-01-03T16:00", est_dep=True, act="Discharge", voy="26DPP142", tbc=True,
             note='Discharge; all fast 29 Dec 10:24; discharging from 18:18. Discharge suspended 30 Dec 17:00 at terminal request (bad weather); anchored 19:36. Re-berthing delayed by bad sea at the terminal; anchor up 2 Jan 16:21 with pilot on the way; ETD 3 Jan PM (agent, TBC); then Dalian bunkers.'),
        dict(port="Dalian", arr=None, dep="2027-01-06T08:00", est_dep=True, act="Bunkers", voy="26DPP142", tbc=True,
             note='Bunkers after Dongying; ETA about 5–6 Jan (bunker agent); open Dalian (TBC).')],
    "XANTHOS": [
        dict(port="Manaus", arr="2026-12-04T13:00", dep=None, act="Discharge", voy="26DPP129", tbc=False,
             note='Discharge and tank preparation completed'),
        dict(port="Itacoatiara", arr="2026-12-09T16:00", dep="2026-12-16T23:24", act="Load", voy="26DPP150", tbc=False,
             note='Loaded at anchorage 10 Dec 06:48 to 16 Dec 01:18; sailed 16 Dec 23:24 downriver. ETA Macapá 18 Dec 19:30.'),
        dict(port="BarraNorte", arr="2026-12-18T20:12", dep="2026-12-21T21:36", act="Transit", voy="26DPP150", tbc=True,
             note='Waited at Macapá anchorage from 18 Dec 20:12 for the North Bar tide; passed Barra Norte 21 Dec 12:18; sea passage from 21 Dec 21:36.'),
        dict(port="Guayanilla", arr="2026-12-26T17:00", etb="2026-12-26T18:42", dep="2026-12-28T14:00", act="Discharge", voy="26DPP150", tbc=False,
             note='NOR 26 Dec 17:00, all fast 18:42; bunkered overnight; discharged 27 Dec 08:06 to 28 Dec 03:48; sailed 28 Dec 14:00 for San Juan.'),
        dict(port="SanJuan", arr="2026-12-29T06:18", etb="2026-12-29T15:00", dep="2027-01-01T14:00", act="Discharge", voy="26DPP150", tbc=False,
             note='Discharge of the balance; NOR 29 Dec 06:18; all fast Dock D 15:00; discharging (brief stop 21:30–23:18 for a line shift). discharge completed 1 Jan 01:24 after shore stops; unberthed 12:54, sailed 1 Jan 14:00 (master).'),
        dict(port="PuertoLaCruz", arr="2027-01-03T22:00", dep=None, act="Load", voy="26DPP177", tbc=True,
             note="Next voyage (26DPP177): load at the refinery terminal; voyage orders issued, full speed from San Juan; ETA 3 Jan 22:00 (master); about 2 days in port assumed; then St. Charles, LA."),
        dict(port="StCharles", arr=None, dep=None, act="Discharge", voy="26DPP177", tbc=True,
             note='Discharge; arrival worked out from the Puerto La Cruz sailing (est.).')],
    "VICTORY": [
        dict(port="StJames", arr="2026-11-29T19:00", dep="2026-12-06T09:54", act="Load", voy="26DPP157", tbc=False,
             note='Loaded; sailed 06 Dec 09:54'),
        dict(port="Palenque", arr="2026-12-11T19:00", etb="2026-12-17T09:00", dep="2026-12-18T08:00", act="Discharge", voy="26DPP157", tbc=False,
             note='SBM approach delayed by weather 13–17 Dec. All fast 17 Dec 09:00; discharged 12:36 to 18 Dec 03:36; sailed 18 Dec 08:00 for Galveston.'),
        dict(port="Galveston", arr="2026-12-23T14:00", etb="2026-12-24T01:06", dep="2026-12-25T03:30", act="Load", voy="26DPP172", tbc=False,
             note='Loaded; NOR 23 Dec 14:00. All fast Dock 5 24 Dec 01:06; loaded 03:48 to 23:54. Sailed 25 Dec 03:30.'),
        dict(port="BarraNorte", arr="2027-01-05T08:00", dep=None, act="Transit", voy="26DPP172", tbc=True,
             note='Amazon bar inbound; Fazendinha pilot station 5 Jan 08:00 (authorities board 08:30, river pilots 12:00); Itacoatiara 8 Jan AM, Manaus 8 Jan PM (agent, wp).'),
        dict(port="Manaus", arr="2027-01-08T16:00", dep="2027-01-19T16:00", act="Discharge / load", voy="26DPP172", tbc=True,
             note='ETB 8 Jan PM; discharge (26DPP172) ETC 11 Jan PM; 12 Jan to anchor for tank cleaning; load berth 13 Jan PM (26DPP159), ETC 18 Jan PM, ETS 19 Jan PM (agent, TBC); Barra Norte window 21–25 Jan.'),
        dict(port="BarraNorte", arr="2027-01-22T16:00", dep=None, act="Transit", voy="26DPP159", tbc=True,
             note='Amazon bar outbound, about 22 Jan PM; departure tidal window 21–25 Jan only (next 20–23 Feb).'),
        dict(port="Guayanilla", arr="2027-01-28T16:00", dep=None, act="Discharge", voy="26DPP159", tbc=True,
             note='Discharge; ETA about 28 Jan PM (TBC), after the 21–25 Jan Barra Norte tidal window.')],
    "HIGH CHALLENGE": [
        dict(port="Valencia", arr="2026-12-09T16:00", etb="2026-12-11T08:00", dep="2026-12-13T09:00", act="Discharge",
             voy="26DPP151", tbc=False, note='All fast 12 Dec 07:30; discharge completed 13 Dec 06:06; sailed 13 Dec 10:24'),
        dict(port="Barcelona", arr="2026-12-14T00:24", dep="2026-12-16T04:00", act="Discharge", voy="26DPP151", tbc=True,
             note='All fast pier 26A 14 Dec 03:24; discharge completed 15 Dec 15:36; bunkered; left the berth 16 Dec 16:48 for the anchorage'),
        dict(port="BarcelonaAnch", arr="2026-12-16T18:00", etb="2026-12-19T12:00", dep="2026-12-21T08:00", act="Load", voy="26DPP174", tbc=True,
             note='All fast pier 34B 19 Dec 15:24; loading held by weather until 21 Dec 13:00; completed 23 Dec 01:00; sailed 23 Dec 06:42.'),
        dict(port="Skikda", arr="2026-12-24T12:00", etb="2026-12-30T12:24", dep="2027-01-01T23:00", act="Discharge", voy="26DPP174", tbc=False,
             note="Discharge; NOR 24 Dec 12:00; drifted off the port, berthing held by heavy swell. All fast pier P2 (New Port) 30 Dec 12:24; terminal line flush 19:36–23:48; main discharge 31 Dec 00:12 to 1 Jan 12:06, line-flush parcel completed 18:24; sailed 1 Jan 23:00 and redelivered to owners on dropping the pilot.")],
    "ATA VOYAGER": [
        dict(port="Georgetown", arr="2026-12-06T20:00", dep="2026-12-09T08:00", act="Discharge", voy="26DPP158", tbc=False,
             note='Discharged; sailed 09 Dec'),
        dict(port="StCroix", arr="2026-12-12T09:30", dep="2026-12-14T21:00", act="Load", voy="26DPP160", tbc=False,
             note='All fast 13 Dec 00:42; loading completed 14 Dec 15:48; sailed 14 Dec 21:00'),
        dict(port="Antigua", arr="2026-12-15T22:30", etb="2026-12-16T08:00", dep="2026-12-18T09:00", est_dep=True, act="Discharge", voy="26DPP160", tbc=True,
             note='Part discharge for Monarca 1; all fast Sea Island Jetty 16 Dec 09:33; discharge completed 17 Dec 18:12; internal transfer for the Georgetown draft; sailed 18 Dec 08:00.'),
        dict(port="Georgetown", arr="2026-12-22T06:48", etb="2026-12-22T14:24", dep="2026-12-24T15:54", act="Discharge", voy="26DPP160", tbc=False,
             note='NOR 22 Dec 06:48; discharged at Vreed-en-Hoop 22 Dec 17:00 to 23 Dec 05:24; Kingston 23 Dec 17:06 to 24 Dec 13:12. Sailed 24 Dec 15:54.'),
        dict(port="StCroix", arr="2026-12-28T18:30", etb="2026-12-30T03:42", dep="2026-12-31T12:48", act="Load", voy="26DPP162", tbc=False,
             note='Load at Dock 9; NOR 28 Dec 18:30; drifted until the berth was cleared by another ship; all fast 30 Dec 03:42; loaded 30 Dec 10:06 to 31 Dec 04:54; cast off 31 Dec 12:48, sea passage from 13:24 (master).'),
        dict(port="Georgetown", arr="2027-01-04T08:00", dep=None, act="Discharge", voy="26DPP162", tbc=True,
             note='Discharge at Vreed-en-Hoop, then Kingston; ETA 4 Jan 08:00 (master), delivery window 3–5 Jan; about 2 days in port assumed.')],
    "MONARCA 1": [
        dict(port="VreedEnHoop", arr="2026-12-07T12:00", etb="2026-12-10T14:30", dep="2026-12-13T08:00", act="Discharge",
             voy="26DPP143", tbc=False, note='All fast 10 Dec 16:36; discharge completed 11 Dec 04:42; shifted to the Kingston berth'),
        dict(port="Georgetown", arr="2026-12-11T18:00", dep="2026-12-12T17:00", act="Discharge", voy="26DPP143", tbc=False,
             note='Discharge completed 12 Dec 04:18; sailed 12 Dec 18:45'),
        dict(port="Guayanilla", arr="2026-12-17T10:12", etb="2026-12-18T09:30", dep="2027-01-07T12:00", est_dep=True, act="Port call", voy="26DPP161", tbc=True,
             note='Came to load; did not pass the USCG compliance exam 18 Dec and still detained at Guayanilla Bay anchorage. Loading in Puerto Rico cancelled. Release and ETS TBC (shown 7 Jan, est.).'),
        dict(port="Antigua", arr=None, dep=None, act="Load", voy="", tbc=True,
             note='Load (TBC); ETA worked out from the Guayanilla release (est.); about 2 days in port assumed; then Georgetown to discharge.'),
        dict(port="Georgetown", arr=None, dep=None, act="Discharge", voy="", tbc=True,
             note='Discharge; arrival worked out from the Antigua sailing (est.).')],
}
POSLIST_OPEN = {"ASOPOS": ("Manaus, BR", "early Feb (TBC)"), "ATA VOYAGER": ("Georgetown, GY", "about 6 Jan (TBC)"),
                "XANTHOS": ("St. Charles, LA", "mid Jan (TBC)"), "VALLE BIANCA": ("Dock Sud, AR", "about 20 Jan (TBC)"),
                "MONARCA 1": ("Georgetown, GY", "mid Jan (TBC)"), "VALVERDE": ("Dalian, CN", "about 6 Jan (TBC)"), "HIGH CHALLENGE": ("Skikda, DZ", "redelivered 1 Jan")}   # where emails since the list change the open position / date (list text otherwise)
POSLIST_STATUS = {   # where the list's remarks (and agents' updates) say more than the times do
    "ASOPOS": 'Laden to Guayanilla, ETA pilot station 2 Jan 22:00 (wsnp). Next voyage 26DPP178: load Galveston 12–15 Jan, Barra Norte 27 Jan, discharge Manaus about 30 Jan, then back-load there (all TBC).',
    "VALLE BIANCA": 'Sailed Balboa 31 Dec 17:30 after discharge and bunkers; next voyage: load Dock Sud (26DPP183, pending acceptance) via Magellan, Recalada pilot 18 Jan 17:00 (master, TBC).',
    "VALVERDE": 'At Dongying anchorage since 30 Dec 19:36, part discharged; discharge suspended for bad weather. Re-berthing delayed by bad sea; anchor up 2 Jan 16:21 to go back alongside; ETD 3 Jan PM (TBC); then Dalian bunkers about 5–6 Jan (TBC).',
    "XANTHOS": 'Sailed San Juan 1 Jan 14:00 after discharge; next voyage 26DPP177: load Puerto La Cruz, ETA 3 Jan 22:00 (master), then St. Charles, LA.',
    "VICTORY": 'At sea in the Caribbean, laden; Fazendinha pilot station 5 Jan 08:00; Manaus 8 Jan, discharge then load, ETS about 19 Jan; Barra Norte outbound about 22 Jan; Guayanilla about 28 Jan (TBC).',
    "HIGH CHALLENGE": "Redelivered to owners 1 Jan at Skikda, on dropping the outbound pilot 23:00 LT. Discharge completed 1 Jan 18:24; sailed 23:00.",
    "ATA VOYAGER": 'All fast Dock 9, St. Croix 30 Dec 03:42 after drifting since 28 Dec (berth occupied); loaded and sailed 31 Dec 13:24; to Georgetown, ETA 4 Jan 08:00 (master), discharge at Vreed-en-Hoop then Kingston.',
    "MONARCA 1": 'Still detained by the USCG at Guayanilla, PR (since 18 Dec); loading in Puerto Rico cancelled; owners asking the USCG for a single voyage to Trinidad for repairs; class surveyor attends 2 Jan, then flag and USCG review; then Antigua (TBC).',
}
POSLIST_NOTES = []


# Latest noon reports from the vessels (Outlook, 10 Dec 2026). Times UTC; positions as reported.
# eta: the master's own ETA for the next port, local time as written in the report.
NOON_REPORTS = {
    "ASOPOS": dict(time="2027-01-01T16:00:00Z", lat=23.8267, lon=-68.7333, sog=13.0, hdg=170, cond="Laden", where="North of Puerto Rico, rough weather; 411 nm to go",
                   eta="Guayanilla 2 Jan 22:00 LT", eta_iso="2027-01-02T22:00", eta_port="Guayanilla"),
    "VALLE BIANCA": dict(time="2027-01-01T17:00:00Z", lat=4.6453, lon=-80.1058, sog=13.6, hdg=188, cond="Ballast", where="Pacific, off Colombia, to Magellan; 5,060 nm to Dock Sud", eta="Recalada 18 Jan 17:00"),
    "VALVERDE": dict(time="2027-01-02T08:21:00Z", lat=38.18, lon=119.12, sog=0.0, hdg=311, cond="Laden", where="Anchor up off Dongying to re-berth", eta="Berth 2 Jan evening"),
    "VICTORY": dict(time="2027-01-01T16:00:00Z", lat=12.2383, lon=-59.1733, sog=13.8, hdg=127, cond="Laden", where="East of Barbados, to the Amazon; 1,100 nm to go",
                    eta="Fazendinha pilot station 5 Jan 08:00 LT, wp", eta_iso="2027-01-05T08:00", eta_port="BarraNorte"),
    "HIGH CHALLENGE": dict(time="2027-01-01T22:00:00Z", lat=36.8893, lon=6.9457, sog=None, hdg=None, cond="Ballast", where="Redelivered to owners off Skikda (pilot dropped)", eta=None),
    "ATA VOYAGER": dict(time="2026-12-31T17:24:00Z", lat=17.66, lon=-64.76, sog=8.6, hdg=150, cond="Laden", where="Sailed St. Croix 31 Dec 13:24; 783 nm to go", eta="Georgetown 4 Jan 08:00"),
    "MONARCA 1": dict(time="2026-12-21T16:00:00Z", lat=17.995, lon=-66.777, sog=0.0, hdg=None, cond="Ballast", where='At anchor, Guayanilla Bay, detained by USCG',
                      eta='Loading and ETS TBC'),
    "XANTHOS": dict(time="2027-01-01T18:00:00Z", lat=18.47, lon=-66.11, sog=11.7, hdg=None, cond="Ballast", where="Sailed San Juan 1 Jan 14:00; 655 nm to go", eta="Puerto La Cruz 3 Jan 22:00"),
}

# Agents' latest ETB / ETS (Outlook, 10-11 Dec 2026). Local times. Only what agents (or port updates sent to them)
# state; anything not given stays as in the position list. berthed = actual all-fast; etc = completion if given.
AGENT_UPDATES = {
    ("VALVERDE", "Dongying"): dict(berthed="2026-12-29T10:24", ets="2027-01-03T16:00", ets_est=True, source="Agent daily report, 21 Dec 02:29Z (ETB 29-30 Dec, ETC/D 1-2 Jan); master ETA, 21 Dec 01:57Z", note=''),
    ("VALLE BIANCA", "Balboa"): dict(berthed="2026-12-28T01:42", ets="2026-12-31T17:30", ets_est=False, source="Master ETA terminal 27 Dec 20:00, via agent 22 Dec 23:37Z; Position list 21 Dec (ETS 30 Dec PM); Agent LBH berthing prospect and canal booking, 20 Dec 16:53Z and 16:49Z", note=''),
    ("VALLE BIANCA", "Guayanilla"): dict(berthed="2026-12-11T10:36", etc="2026-12-12T17:36", ets="2026-12-13T07:00", source="Agent Ayacol, 13 Dec 01:23Z; master, 13 Dec 01:38Z",
        note=''),
    ("VALLE BIANCA", "SanJuan"): dict(berthed="2026-12-14T12:25", etc="2026-12-16T01:12", ets="2026-12-16T14:00", source="Master's port log, 15 Dec 02:38Z; agent Ayacol (San Juan), 14 Dec 16:28Z, 14:14Z and 13 Dec 17:17Z",
        note=''),
    ("MONARCA 1", "VreedEnHoop"): dict(berthed="2026-12-10T16:36", etc="2026-12-11T04:42", ets="2026-12-11T16:42",
        source="Master's partial SOF and departure report, 11 Dec",
        note=''),
    ("HIGH CHALLENGE", "Valencia"): dict(berthed="2026-12-12T07:30", etc="2026-12-13T06:06", ets="2026-12-13T10:24", source="Master's SOF, 13 Dec 11:07Z; agent Alfaship, 13 Dec 11:35Z",
        note=''),
    ("VALLE BIANCA", "StEustatius"): dict(berthed="2026-12-17T15:18", etc="2026-12-19T17:12", ets="2026-12-20T08:12", source="Master departure notice and SOF, 20 Dec 14:52Z; Master port log, 20 Dec 03:44Z; Agent ETD, 19 Dec 22:32Z; master loading completed, 19 Dec 21:36Z; Agent ETC, 19 Dec 14:01Z; master ETC and ETA Cristobal, 19 Dec 12:14Z and 12:20Z; Master ETC, 19 Dec 00:22Z; Agent ETC, 18 Dec 22:18Z; Agent loading update, 18 Dec 17:24Z; master's port log, 17 Dec 19:37Z", note=''),
    ("MONARCA 1", "Guayanilla"): dict(berthed="2026-12-18T11:00", ets="2027-01-07T12:00", ets_est=True, source="Master, anchored Guayanilla Bay, 19 Dec 23:49Z; Ship manager, 19 Dec 03:15Z (USCG hold, class attending); Operator, 19 Dec 00:03Z (USCG hold); Agent arrival times, 18 Dec 17:35Z", note=''),
    ("VICTORY", "Palenque"): dict(berthed="2026-12-17T09:00", etc="2026-12-18T03:36", ets="2026-12-18T08:00", source="Agent departure report, 18 Dec 12:21Z; Master SOF, 18 Dec 07:47Z; Master ETC, 18 Dec 00:49Z; Agent ETC, 17 Dec 20:18Z; Agent and master SOF, 17 Dec 13:18Z; Agent, 15 Dec 00:58Z; agent, 14 Dec 20:07Z and 18:44Z; master, 14 Dec 20:52Z and 17:41Z; agent, 13 Dec",
        note=''),
    ("ATA VOYAGER", "StCroix"): dict(berthed="2026-12-13T00:42", etc="2026-12-14T15:48", ets="2026-12-14T21:00",
        source="Agent Seaport final times, 15 Dec 14:54Z; agent Seaport, 14 Dec 16:41Z and 11:41Z; master's noon report, 14 Dec; inspector, 14 Dec 01:31Z; agent Seaport, 13 Dec 21:51Z and 11:24Z; master's re-tendered NOR, 13 Dec 05:04Z",
        note=''),
    ("ATA VOYAGER", "Antigua"): dict(berthed="2026-12-16T09:33", etc="2026-12-17T18:12", ets="2026-12-18T08:00", source="Master departure notice, 18 Dec 18:43Z; Master, 17 Dec 22:39Z and noon report 22:59Z; Antigua agent, 15 Dec (pilot confirmed); Antigua agent, 14 Dec 14:44Z",
        note=''),
    ("MONARCA 1", "Georgetown"): dict(berthed="2026-12-11T17:36", etc="2026-12-12T04:18", ets="2026-12-12T17:12", source="Master's departure report, 13 Dec 00:21Z",
        note=''),
    ("ASOPOS", "NYH"): dict(source="Position list 21 Dec (ETB earliest 22 Dec AM, ETS 24 Dec AM); agent Moran, 20 Dec 20:19Z; Agent Moran, 15 Dec 21:44Z; agent Moran, 14 Dec 22:20Z, 14:08Z and 12 Dec 21:16Z; position list, 14 Dec",
        note=''),
    ("HIGH CHALLENGE", "BarcelonaAnch"): dict(berthed="2026-12-19T15:24", etc="2026-12-23T01:00", ets="2026-12-23T06:42", ets_est=False, source="Master noon report 22 Dec 13:43Z (port ETD 23 Dec 04:00); Master and agent time sheet, 22 Dec 08:12Z (ETC 22 Dec 23:00); Master ETC, 21 Dec 19:08Z; Agent revised dates, 21 Dec 15:21Z; Position list 21 Dec (loading from 21 Dec 13:00, ETC/ETS 22 late PM-23 AM); Master ETA Skikda, 21 Dec 08:54Z; agent weather note, 21 Dec 07:59Z; Master ETA Skikda, 20 Dec 08:52Z; Master NOR and ETA, 19 Dec 14:45Z and 15:00Z; agent, 19 Dec 14:43Z; Agent prospects, 18 Dec 11:51Z; master noon ETD, 18 Dec 11:30Z; agent line-up, 18 Dec 08:44Z", note=''),
    ("HIGH CHALLENGE", "Barcelona"): dict(berthed="2026-12-14T03:24", etc="2026-12-15T15:36", ets="2026-12-16T16:48", source="Master, 15 Dec 20:44Z and 20:38Z; master's in-port report, 15 Dec 15:32Z; agent Alfaship and master's SOF, 15 Dec 15:05Z and 14:57Z; master, 15 Dec 11:08Z; master's SOF update, 15 Dec 07:34Z and 14 Dec 11:33Z; agent Alfaship, 15 Dec 08:10Z; agent Alfaship (Barcelona), 14 Dec 11:22Z",
        note=''),
}
# Vessels redelivered to their owners (Amit, 29 Dec): vessel -> redelivery time, UTC, as "YYYY-MM-DDTHH:MM".
# A vessel stays on the site for 10 days after redelivery, then the build leaves it out.
REDELIVERED = {"HIGH CHALLENGE": "2027-01-01T22:00"}   # UTC; master redelivery certificate, DLOSP Skikda 1 Jan 23:00 LT
REDELIVERY_KEEP_DAYS = 10
INTERNAL_FILE = "novum-fleet-tracker-internal.html"   # gitignored: holds commercial cargo data


def default_stay(s):
    """Hours in port when the ETB/ETS is TBC and there is no reliable information: about 2 days (Amit, 17 Dec)."""
    return 2 if s.get("act") == "Transit" else 48


def vessel_key(name):   # "MONARCA I" and "Monarca 1" are the same ship
    k = B.norm(name)
    return re.sub(r"I$", "1", k) if re.search(r"[A-Z]I$", k) and not k.endswith("II") else k


def apply_agent_updates(vessel, stops):
    """Take ETB/ETS from the agents; where a later ETB pushes past the listed ETS, keep the listed time alongside
    (at least 12 h) and move the sailing and the following calls back by the same amount (marked as estimated)."""
    t, iso = B.t, B.iso
    used = set()
    for i, s in enumerate(stops):
        k = next(((vn, port) for (vn, port) in AGENT_UPDATES if vessel_key(vn) == vessel_key(vessel) and port == s["port"]), None)
        if not k or k in used:   # an agent update belongs to the first call at that port only
            continue
        used.add(k); u = AGENT_UPDATES[k]
        old_etb = s.get("etb") or s.get("arr")
        s["agent"] = dict(source=u["source"], note=u["note"])
        if u.get("berthed"):
            s["etb"] = u["berthed"]; s["agent"]["berthed"] = True
        if u.get("etb"):
            s["etb"] = u["etb"]
        if u.get("etc"):
            s["agent"]["etc"] = u["etc"]
        if u.get("ets"):
            s["dep"] = u["ets"]
            if u.get("ets_est"):
                s["est_dep"] = True
        new_etb = s.get("etb")
        if new_etb and s.get("dep") and t(new_etb) >= t(s["dep"]) - dt.timedelta(hours=6):
            stay = max((t(s["dep"]) - t(old_etb)) if old_etb else dt.timedelta(hours=24), dt.timedelta(hours=12))
            shift = t(new_etb) + stay - t(s["dep"])
            s["dep"] = iso(t(s["dep"]) + shift); s["est_dep"] = True
            s["agent"]["shifted"] = round(shift.total_seconds() / 3600)
            for n in stops[i + 1:]:          # later calls move back by the same amount
                for k in ("arr", "dep", "etb"):
                    if n.get(k):
                        n[k] = iso(t(n[k]) + shift)
                n["est_arr"] = n["est_dep"] = True
                n["shifted"] = round(shift.total_seconds() / 3600)


def read_ops():
    """Cargo lines from the operations update emails (data/ops_*.json, made by tools/ops_from_msg.py). INTERNAL ONLY.
    Newest file wins per vessel + ref + product; lines only in older files are kept only for real refs ("26...")."""
    files = sorted((HERE / "data").glob("ops_*.json"))
    if not files:
        return None, []
    key = lambda r: (vessel_key(r.get("VESSEL / BARGES", "")), (r.get("REF") or "").strip(), (r.get("PRODUCT") or "").strip())
    merged, src, latest_keys = {}, {}, set()
    for f in files:   # oldest first
        dd = json.loads(f.read_text()); fd = re.search(r"(\d{4}-\d{2}-\d{2})", f.name)
        for r in dd.get("rows", []):
            merged[key(r)] = r; src[key(r)] = fd[1] if fd else None
        if f == files[-1]:
            latest_keys = {key(r) for r in dd.get("rows", [])}
    d = json.loads(files[-1].read_text())
    clean = lambda v: "" if str(v or "").strip() in ("/", "-") else str(v or "").strip()
    rows = []
    for k, r in merged.items():
        if not (k in latest_keys or k[1].startswith("26")):
            continue
        g = lambda c: clean(r.get(c))
        rows.append(dict(operator=g("OPERATOR"), vessel=g("VESSEL / BARGES"), ref=g("REF"), product=g("PRODUCT"),
                         buy=g("BUY"), loadport=g("LOADPORT"), qty=g("QTY (BBLS)"), loading_window=g("LOADING WINDOW"),
                         nor_load=g("NOR"), bl=g("B/L"), sale=g("SALE"), disport=g("DISPORT"),
                         delivery_window=g("DELIVERY WINDOW"), nor_disch=g("NOR 2"), cod=g("COD / PUMP DATE"),
                         dem=g("DEM RATE"), credit=g("CREDIT STATUS"), update=g("OPS UPDATE"), asof=src[k]))
    m = re.search(r"(\d{4}-\d{2}-\d{2})", files[-1].name)
    print(f"Operations update: {d.get('subject')} ({len(rows)} cargo lines)")
    return dict(subject=d.get("subject"), date=m[1] if m else None), rows


# ----------------------------------------------------------------------------- read IMOS
LABELS = ["CP Date", "Charterer", "Broker", "Coordinator", "Voyage Remarks", "Cargo ID", "Rate", "Option",
          "Demurrage Rate", "Laycan", "Agent", "Inspector", "ROB Arr"]

def fields(text):
    out, last = {}, None
    for ln in text.split("\n"):
        ln = ln.strip()
        if not ln:
            continue
        m = re.match(r"^(%s):\s*(.*)$" % "|".join(map(re.escape, LABELS)), ln)
        if m:
            last = m[1]; out[last] = m[2].strip()
        elif last:
            out[last] = (out[last] + " " + ln).strip()
    return {k: re.sub(r"\s+", " ", v).strip() for k, v in out.items()}

def imos_time(s):
    m = re.match(r"(\d+)/(\d+)/(\d{4}) (\d+):(\d+)", (s or "").strip())
    return dt.datetime(int(m[3]), int(m[1]), int(m[2]), int(m[4]), int(m[5])) if m else None

def read_imos(path):
    raw = path.read_text(encoding="utf-8").replace(" ", " ")
    html = raw[raw.index("<html"):raw.rindex("</html>") + 7]
    soup = BeautifulSoup(html, "lxml")
    as_of = imos_time(re.search(r"as of ([\d/]+ [\d:]+)", soup.get_text())[1])
    voyages, cur = [], None
    for tr in soup.select("table.positionList tr"):
        tds = tr.find_all("td", recursive=False)
        if not tds:
            continue
        span = tds[0].find("span", class_="positionListVesselVoyage")
        if span:
            name, voy = [x.strip() for x in span.get_text().split("/")]
            f = fields(tds[0].get_text("\n"))
            cur = dict(vessel=name, voyage=voy, charterer=f.get("Charterer", ""), remarks=f.get("Voyage Remarks", ""),
                       cargo_id=f.get("Cargo ID", ""), calls=[])
            voyages.append(cur)
            continue
        port = tds[0].find("span", class_="portcallPort")
        if port and len(tds) >= 7 and cur:
            func, pname = [x.strip() for x in port.get_text().split(" - ", 1)]
            text = tds[0].get_text("\n"); f = fields(text)
            rob = re.search(r"ROB Arr:\s*LSF:([\d.]+)\s*/\s*LSM:([\d.]+)", text)
            cargoes = [(re.sub(r"\s+", " ", m[1]).strip(), float(m[2]))
                       for m in re.finditer(r"<b>(.*?)</b>\s*([\d.]+) MT", str(tds[1]), re.S)]
            bold = lambda td: "bold" in (td.get("style") or "")
            cur["calls"].append(dict(
                func=func, imos_port=pname, agent=f.get("Agent", ""),
                rob=(float(rob[1]), float(rob[2])) if rob else None,
                cargoes=[c for c in cargoes if c[0] or c[1]],
                arr=imos_time(tds[2].get_text()), arr_act=bold(tds[2]),
                dep=imos_time(tds[6].get_text()), dep_act=bold(tds[6]), voy=voy, voy_remarks=cur["remarks"]))
    return as_of, voyages


def read_signal(path):
    """Signal AIS daily export -> {normalised name: [days...]}, same shape as build.read_signal_positions."""
    if not path.exists():
        print(f"  ! {path.name} not found; added ships have no Signal track"); return {}
    import openpyxl
    rows = list(openpyxl.load_workbook(path, data_only=True).worksheets[0].iter_rows(values_only=True))
    col = {str(h).strip(): i for i, h in enumerate(rows[0]) if h}
    out = {}
    for r in rows[1:]:
        if not r or not r[col["VesselName"]] or r[col["AverageLatitude"]] is None:
            continue
        g = lambda k: r[col[k]] if k in col else None
        day, eta = g("DayDate"), g("EtaToDestination")
        out.setdefault(B.norm(g("VesselName")), []).append(dict(
            day=day.date().isoformat() if isinstance(day, dt.datetime) else str(day)[:10],
            lat=round(float(g("AverageLatitude")), 4), lon=round(float(g("AverageLongitude")), 4),
            sog=g("Speed"), heading=g("HeadingDirection"), state=g("LoadingState"), move=g("MovementState"),
            dest=g("AisDestinationPortName"), dest_country=g("AisDestinationCountryName"),
            eta=eta.strftime("%Y-%m-%dT%H:%M") if isinstance(eta, dt.datetime) else None,
            draught=g("AverageDraught"), cargo=g("CargoType") or None, days_since_ais=g("DaysSinceLastAis"),
            voyage=g("VoyageNumber")))
    for k in out:
        out[k].sort(key=lambda x: x["day"])
    return out


# Signal days left out on Novum's instruction (vessel, day): a bad fix that distorts the projected track.
SIGNAL_SKIP = {("ASOPOS", "2026-12-01")}

def merge_signal(old, new, name=""):
    """Daily Signal rows, one per day; the newer export wins on days both have. Days in SIGNAL_SKIP are dropped."""
    by_day = {r["day"]: r for r in old}
    by_day.update({r["day"]: r for r in new})
    return [by_day[d] for d in sorted(by_day) if (name, d) not in SIGNAL_SKIP]


# ----------------------------------------------------------------------------- previous build
def read_base():
    h = BASE_HTML.read_text()
    m = re.search(r'<script id="fleet-data" type="application/json">(.*?)</script>', h, re.S)
    if not m:
        sys.exit(f"{BASE_HTML.name}: no fleet data found; copy index.html from the original tracker to {BASE_HTML.name}")
    return json.loads(m[1])


def cargo_ref(remarks):
    m = re.search(r"\b\d{2}DPP\d+\b", remarks or "")
    return m[0] if m else ""

def fdt(d, act=None):
    s = d.strftime("%d %b %H:%M")
    return s + (" (actual)" if act else "") if act is not None else s

def merge_same_port(calls):
    """Two calls in a row at the same port (e.g. discharge then 'other' at Manaus) become one stop."""
    out = []
    for c in calls:
        if out and out[-1]["key"] == c["key"]:
            p = out[-1]
            p["dep"], p["dep_act"] = c["dep"], c["dep_act"]
            p["extra"].append(c)
            if p["func"] not in "LD" and c["func"] in "LD":
                p["func"] = c["func"]
        else:
            out.append(dict(c, extra=[]))
    return out

def parse_old_open(s, year):
    m = re.search(r"(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]{3})", s or "")
    if not m:
        return None
    try:
        return dt.datetime.strptime(f"{m[1]} {m[2]} {year}", "%d %b %Y")
    except ValueError:
        return None


# ----------------------------------------------------------------------------- build
def read_prev_build():
    """The last published build (index.html), used when the IMOS report isn't on this machine."""
    h = (HERE / "index.html").read_text(encoding="utf-8")
    i = h.find('{"report_date"')
    if i < 0:
        sys.exit("No IMOS report and no previous build in index.html to start from")
    d, _ = json.JSONDecoder().raw_decode(h[i:])
    return {B.norm(v["name"]): v for v in d["vessels"]}, d.get("signal_file")


def build():
    PREV, prev_sig = {}, None
    if SRC.exists():
        as_of, voyages = read_imos(SRC)
    else:   # no IMOS report: keep the last published schedule and apply POSLIST / agent / noon updates on top
        PREV, prev_sig = read_prev_build()
        as_of, voyages = dt.datetime.now(dt.timezone.utc).replace(tzinfo=None), []
        print(f"No {SRC.name}; starting from the previous build (index.html), {len(PREV)} vessels")
    base = read_base()
    base_by = {B.norm(v["name"]): v for v in base["vessels"]}
    # newest Signal export for the fleet (data/signal_positions_*.xlsx), merged over the track in base.html
    sig_files = sorted((HERE / "data").glob("signal_positions_*.xlsx"))
    sig_new = read_signal(sig_files[-1]) if sig_files else {}
    sig_name = sig_files[-1].name if sig_files else (prev_sig if PREV else None) or base.get("signal_file")
    if sig_files:
        print(f"Signal export {sig_name}: {', '.join(f'{k} {len(v)}d' for k, v in sig_new.items())}")
    wb_by, wb_charter = {}, {}
    if B.XLSX.exists():   # data/positions.xlsx: particulars, open position, remarks, charter dates
        wb_date, wb_vessels, _sire, wb_charter = B.read_workbook()
        wb_by = {v["key"]: v for v in wb_vessels}
        print(f"Position list {B.XLSX.name}: {wb_date}; {len(wb_vessels)} vessels")
    if not PREV:
        print(f"IMOS report as of {as_of}; {len(voyages)} voyages. Previous build: {base['source']} ({base['report_date']})")
    out, notes = [], []
    for name in VESSELS:
        vs = sorted([v for v in voyages if v["vessel"] == name], key=lambda v: v["calls"][0]["arr"])
        if not vs and B.norm(name) in PREV:   # previous build: same origin, open position and texts
            p = PREV[B.norm(name)]
            stops, origin = [], (dict(port=p["origin"]["port"], dep=p["origin"]["dep"]) if p.get("origin") else None)
            status, current, remarks = p.get("status"), p.get("current"), p.get("remarks")
            open_pos, open_date = p.get("open_pos"), p.get("open_date")
        elif not vs:
            print(f"  ! {name}: not in the IMOS report"); continue
        else:
            calls = [c for v in vs for c in v["calls"]]
            for c in calls:
                c["key"] = IMOS_PORT.get(c["imos_port"], "?" + c["imos_port"])
            calls = merge_same_port(calls)
            past = [c for c in calls if c["dep"] and c["dep"] <= as_of]
            ahead = [c for c in calls if not (c["dep"] and c["dep"] <= as_of)]
            last_done = past[-1] if past else None
            for c in ([last_done] if last_done else []) + ahead:   # only calls drawn on the map need a position
                if c["key"].startswith("?"):
                    sys.exit(f"{name}: no map position for IMOS port {c['imos_port']!r}; add it to IMOS_PORT / build.PORTS")

            stops = []
            for c in ahead:
                ref = cargo_ref(c["voy_remarks"])
                cargo = "; ".join(f"{g.title() or 'Cargo'} {q:,.0f} MT" for g, q in c["cargoes"])
                extra = "; then " + ", ".join(FUNC_NAME.get(x["func"], x["func"]).lower() for x in c["extra"]) if c["extra"] else ""
                bits = [f"{FUNC_NAME.get(c['func'], c['func'])} (IMOS {c['func']}){extra}",
                        f"ETA {fdt(c['arr'])}{' actual' if c['arr_act'] else ''}",
                        f"ETS {fdt(c['dep'])}{' actual' if c['dep_act'] else ''}"]
                if cargo: bits.append(cargo)
                if c["agent"]: bits.append(f"Agent {c['agent']}")
                if c["rob"]: bits.append(f"ROB arr LSF {c['rob'][0]:,.0f} / LSM {c['rob'][1]:,.0f}")
                stop = dict(port=c["key"], arr=B.iso(c["arr"]), dep=B.iso(c["dep"]) if c["dep"] else None,
                            act=FUNC[c["func"]], voy=ref or f"Voy {c['voy']}", tbc=not (c["arr_act"] or c["dep_act"]),
                            note="; ".join(bits))
                if c["arr_act"] and c["arr"] <= as_of:
                    stop["alongside"] = True   # IMOS has an actual arrival, so the ship is in port
                stops.append(stop)
            origin = None
            if last_done and stops:
                origin = dict(port=last_done["key"], dep=B.iso(last_done["dep"]))

            # status and the particulars' "current position" column
            here = next((c for c in ahead if c["arr"] <= as_of), None)
            if here:
                status = f"In port ({FUNC_NAME.get(here['func'], 'port call').lower()})"
                current = f"At {B.PORTS[here['key']][0]} since {fdt(here['arr'])}"
            elif ahead:
                status = "At sea"
                current = f"At sea to {B.PORTS[ahead[0]['key']][0]}, ETA {fdt(ahead[0]['arr'])}"
            else:
                status = "Open"
                current = f"Open since {fdt(calls[-1]['dep'])}"
            end = calls[-1]
            open_pos = B.PORTS[end["key"]][0] + ("" if end["dep_act"] else " (est.)")
            open_date = end["dep"].strftime("%d %b %H:%M") if end["dep"] else "TBC"
            remarks = " | ".join(
                f"Voy {v['voyage']}: " + " - ".join(f"{c['func']} {c['imos_port'].title()}" for c in v["calls"])
                + (f" ({v['remarks']})" if v["remarks"] else "") for v in vs if any(c["dep"] is None or c["dep"] > as_of for c in v["calls"]))

        b = base_by.get(B.norm(name))
        if b is None:
            print(f"  ! {name}: no particulars in the previous build")
            b = dict(name=name, segment=None, year=None, dwt=None, cubics=None, draft=None, beam=None, loa=None,
                     cargoes=None, signal=[], charter=None)
        if B.norm(name) in PREV:   # particulars, charter and AIS track as last published
            b = {k: PREV[B.norm(name)].get(k) for k in ("name", "segment", "year", "dwt", "cubics", "draft", "beam", "loa",
                                                 "cargoes", "signal", "charter")}
        charter = b.get("charter")
        w = wb_by.get(B.norm(name))
        if w:   # newer position list: particulars and the list's own text win
            b = dict(b, **{k: w[k] for k in ("name", "segment", "year", "dwt", "cubics", "draft", "beam", "loa", "cargoes")})
            open_pos, open_date = w["open_pos"], w["open_date"]
            current, remarks = w["current"] or current, w["remarks"] or remarks
            c = wb_charter.get(B.norm(name))
            if c:
                charter = dict(delivery=c.get("delivery"), earliest=B.parse_charter_date(c.get("earliest")),
                               latest=B.parse_charter_date(c.get("latest")),
                               earliest_raw=c.get("earliest"), latest_raw=c.get("latest"))
        if name in POSLIST_OPEN:
            open_pos, open_date = POSLIST_OPEN[name]
        if name in POSLIST:
            stops = [dict(x) for x in POSLIST[name]]
            here = next((x for x in stops if x["arr"] and B.t(x["arr"]) <= as_of), None)
            if name in POSLIST_STATUS:
                status = POSLIST_STATUS[name]
            elif here and here["act"] == "Port call":
                status = "At anchorage"
            elif here:
                status = "In port (" + {"Load": "loading", "Discharge": "discharging"}.get(here["act"], here["act"].lower()) + ")"
            else:
                status = "At sea"
        print(f"  {name}: {status}; {len(stops)} calls ahead; open {open_pos} {open_date}")

        v = dict(name=b["name"], segment=b.get("segment"), year=b.get("year"), dwt=b.get("dwt"), cubics=b.get("cubics"),
                 draft=b.get("draft"), beam=b.get("beam"), loa=b.get("loa"), cargoes=b.get("cargoes"),
                 open_pos=open_pos, open_date=open_date, current=current, remarks=remarks,
                 status=status, signal=merge_signal(b.get("signal", []), sig_new.get(B.norm(name), []), name), charter=charter,
                 sched=dict(status=status, origin=origin["port"] if origin else None,
                            origin_dep=origin["dep"] if origin else None, stops=stops))
        out.append(v)

    ops_src, ops = read_ops()
    # Same leg/route/estimate logic as build.py
    vessels = []
    for v in out:
        sched = v.pop("sched")
        stops = [dict(s) for s in sched["stops"]]
        for s in stops:
            s["name"], s["lat"], s["lon"] = B.PORTS[s["port"]]
            s["est_dep"] = s["est_arr"] = False
            if s.get("drift"):   # slow steaming during the STS: the stop marker sits where the drift starts
                s["lat"], s["lon"] = s["drift"]["lat"], s["drift"]["lon"]
        apply_agent_updates(v["name"], stops)
        legs = []
        for i in range(len(stops) - 1):
            a, c = stops[i], stops[i + 1]
            p = B.route(a["port"], c["port"])
            if a.get("drift") and a["dep"]:   # the next leg starts where the NE drift ends at the ETS
                dr = a["drift"]; nm = max(0, (B.t(a["dep"]) - B.t(dr["t"])).total_seconds() / 3600) * dr["kn"]
                h = math.radians(dr["hdg"]); la = dr["lat"] + nm * math.cos(h) / 60
                lo = dr["lon"] + nm * math.sin(h) / 60 / math.cos(math.radians((la + dr["lat"]) / 2))
                dr["end_lat"], dr["end_lon"] = round(la, 3), round(lo, 3); p[0] = [dr["end_lat"], dr["end_lon"]]
                print(f"  {v['name']}: STS drift ends {la:.2f}, {lo:.2f} ({nm:.0f} nm)")
            d = B.path_nm(p)
            kn = c.pop("speed", None) or B.SPEED_KN   # ordered speed for this leg, where given
            stay = c.pop("stay_h", None)              # time in port when only the arrival is worked out
            if a["dep"] is None and c["arr"]:
                a["dep"], a["est_dep"] = B.iso(B.t(c["arr"]) - dt.timedelta(hours=d / kn)), True
                if a["arr"] and B.t(a["dep"]) < B.t(a.get("etb") or a["arr"]) + dt.timedelta(hours=2):   # next ETA too early
                    a["dep"] = B.iso(B.t(a.get("etb") or a["arr"]) + dt.timedelta(hours=default_stay(a)))
            if c["arr"] is None and a["dep"]:
                c["arr"], c["est_arr"] = B.iso(B.t(a["dep"]) + dt.timedelta(hours=d / kn)), True
                if c["dep"] is None and stay:
                    c["dep"], c["est_dep"] = B.iso(B.t(c["arr"]) + dt.timedelta(hours=stay)), True
                if c["dep"] and B.t(c["dep"]) < B.t(c["arr"]) + dt.timedelta(hours=2):   # keep 2 h in port
                    c["dep"], c["est_dep"] = B.iso(B.t(c["arr"]) + dt.timedelta(hours=2)), True
            nxt = stops[i + 2] if i + 2 < len(stops) else None
            if c["dep"] is None and c["arr"] and not (nxt and nxt["arr"]):   # no ETS and none to work back from
                c["dep"], c["est_dep"] = B.iso(B.t(c.get("etb") or c["arr"]) + dt.timedelta(hours=default_stay(c))), True
            legs.append(dict(path=p, nm=round(d)))
        origin = None
        if sched["origin"] and stops and sched["origin"] != stops[0]["port"]:
            p = B.route(sched["origin"], stops[0]["port"]); d = B.path_nm(p)
            origin = dict(port=sched["origin"], name=B.PORTS[sched["origin"]][0], dep=sched["origin_dep"],
                          est=False, path=p, nm=round(d))
        noon = next((n for k, n in NOON_REPORTS.items() if vessel_key(k) == vessel_key(v["name"])), None)
        # "Reported" on the card: the master's latest noon report where it is newer than the IMOS report (Amit, 30 Dec)
        if noon and noon.get("where") and noon.get("time"):
            nt = dt.datetime.fromisoformat(noon["time"].replace("Z", "+00:00")).replace(tzinfo=None)
            if nt > as_of or not SRC.exists():
                v = dict(v, current=f'{noon["where"]} · {nt.day} {nt.strftime("%b")}')
        vessels.append(dict(v, stops=stops, legs=legs, origin=origin, region=None, window=None,
                            noon=noon,
                            cargo=[o for o in ops if vessel_key(o["vessel"]) == vessel_key(v["name"])]))

    sig_added = read_signal(SIGNAL_ADDED)
    for x in EXTRA:
        track = sig_added.get(B.norm(x["name"])) or PREV.get(B.norm(x["name"]), {}).get("signal") or []
        last = track[-1] if track else None
        stops = [dict(s) for s in x.get("stops", [])]
        for st in stops:
            st["name"], st["lat"], st["lon"] = B.PORTS[st["port"]]
            st["est_dep"], st["est_arr"] = st.get("est_dep", False), st.get("est_arr", False)
        legs = []
        for i in range(len(stops) - 1):
            a, c = stops[i], stops[i + 1]
            p = B.route(a["port"], c["port"]); d = B.path_nm(p)
            kn = c.pop("speed", None) or B.SPEED_KN
            if a["dep"] is None and c["arr"]:
                a["dep"], a["est_dep"] = B.iso(B.t(c["arr"]) - dt.timedelta(hours=d / kn)), True
            if c["arr"] is None and a["dep"]:
                c["arr"], c["est_arr"] = B.iso(B.t(a["dep"]) + dt.timedelta(hours=d / kn)), True
            legs.append(dict(path=p, nm=round(d)))
        if stops:
            end = stops[-1]
            status = x.get("status") or ("At sea" if last and (last["move"] or "").lower() == "seagoing" else "In port")
            current = x.get("current") or (f"Signal AIS {last['day']}: {last['move'].lower()} near {last['lat']:.2f}, {last['lon']:.2f}" if last else "")
            open_pos, open_date = end["name"], "TBC (ETA " + B.t(end["arr"]).strftime("%d %b %H:%M") + " LT)"
        else:
            status = "Last seen (Signal)"
            current = f"Last Signal AIS {last['day']}: {last['move'].lower()}, AIS destination {last['dest']}" if last else ""
            open_pos, open_date = "TBC", ""
        vessels.append(dict(name=x["name"], segment=None, year=x["year"], dwt=x["dwt"], cubics=None, draft=None,
                            beam=x["beam"], loa=x["loa"], cargoes=None, open_pos=open_pos, open_date=open_date,
                            current=current,
                            remarks=f"Not in the IMOS position report. {x['type']}, {x['flag']} flag, IMO {x['imo']}, MMSI {x['mmsi']}. "
                                    "Schedule from Signal AIS.",
                            status=status, signal=track, charter=None, stops=stops, legs=legs, origin=None,
                            region=dict(zip(("label", "lat", "lon", "km"), x["region"])) if x.get("region") else None,
                            window=None, noon=None,
                            cargo=[o for o in ops if vessel_key(o["vessel"]) == vessel_key(x["name"])]))
        print(f"  {x['name']}: {len(track)} Signal days (last {last['day'] if last else '-'}); {len(stops)} stops")
    notes[0:0] = [dict(vessel=v, text=t) for v, t in POSLIST_NOTES]
    if PREV:
        notes.insert(0, dict(vessel="", text=f"Itineraries from the Novum position list of {POSLIST_DATE}, updated from agents', "
                                             "masters' and operators' emails. Particulars, open positions and charter dates "
                                             f"as last published; Signal AIS track from {sig_name}."))
    else:
        notes.insert(0, dict(vessel="", text=f"Itineraries from the Novum position list of {POSLIST_DATE}, with the IMOS Vessel Position "
                                         f"Report of {as_of:%d %b %Y %H:%M} for times the list doesn't give. Particulars, open "
                                         "positions, remarks and charter dates from the position list; Signal AIS track from "
                                         f"{sig_name}."))
    now_utc = dt.datetime.now(dt.timezone.utc).replace(tzinfo=None)
    def gone(name):
        t = next((B.t(x) for k, x in REDELIVERED.items() if vessel_key(k) == vessel_key(name)), None)
        return t is not None and now_utc >= t + dt.timedelta(days=REDELIVERY_KEEP_DAYS)
    for v in [v for v in vessels if gone(v["name"])]:
        print(f"  {v['name']}: redelivered more than {REDELIVERY_KEEP_DAYS} days ago; left off the site")
    vessels = [v for v in vessels if not gone(v["name"])]
    report_date = max(as_of.date(), dt.datetime.strptime(POSLIST_DATE, "%d %b %Y").date() if POSLIST else as_of.date())
    data = dict(report_date=report_date.isoformat(), speed_kn=B.SPEED_KN, source=SRC.name if SRC.exists() else "previous build", notes=notes,
                signal_file=sig_name, ops_source=ops_src, ops=ops,
                generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
                updated_utc=dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"), vessels=vessels)
    tpl = (HERE / "template.html").read_text()
    def write(name, d):
        html = tpl.replace("/*__DATA__*/null", json.dumps(d, separators=(",", ":"), default=str))
        (HERE / name).write_text(html)
        print(f"Wrote {name} ({len(html) // 1024} KB)")
    # Internal version: everything, including cargo lines (counterparties, credit). Gitignored, never published.
    write(INTERNAL_FILE, data)
    # Public version (fleet_map.html / index.html, published by GitHub Pages): no cargo data.
    qty = re.compile(r"(?:approx\.?\s*)?\b\d[\d,.]*\s*(?:MTS?|KT|KB|KBBLS?|BBLS?|M3|CBM|TONS?)\b(?:\s+(?:of\s+)?[A-Z]{2,6}\b)?", re.I)
    unqty = lambda x: re.sub(r"\s{2,}", " ", qty.sub("", x)) if isinstance(x, str) else x   # quantities stay off the public page
    extra = []   # more names to hide, kept out of the public repo (gitignored data/redact_names.txt, one per line)
    try:
        extra = [re.escape(x.strip()) for x in (HERE / "data" / "redact_names.txt").read_text(encoding="utf-8").splitlines() if x.strip()]
    except OSError:
        pass
    names = re.compile(r"\b(?:" + "|".join(["IMTT", "Exolum", "DECAL", "Tradebe", "Valero", "Marathon", "GTI", "CORCO"] + extra) + r")\b\s*", re.I)   # terminal operators too
    unqty_q = unqty
    unqty = lambda x: re.sub(r"\(\s*\)", "", names.sub("", unqty_q(x))).replace(" )", ")").strip() if isinstance(x, str) else x
    public = dict(data, ops=[], ops_source=None,
                  vessels=[dict(v, cargo=[], remarks=unqty(v.get("remarks")), current=unqty(v.get("current"))) for v in data["vessels"]])
    write("fleet_map.html", public)
    write("index.html", public)
    # Test page for layout experiments (Amit, 31 Dec): the ux-test branch's template, published with the same public data at /test/
    ttpl = HERE / "test" / "template.html"
    if ttpl.exists():
        html = ttpl.read_text().replace("/*__DATA__*/null", json.dumps(public, separators=(",", ":"), default=str))
        # Bunker prices are commercial: never in the public page. With local data, write a private copy (gitignored *-internal.html).
        bk = HERE / "test" / "bunker_data.json"
        if bk.exists():
            (HERE / "test" / "bunkers-internal.html").write_text(html.replace("/*__BUNKER__*/null", bk.read_text()))
            print("Wrote test/bunkers-internal.html (private, not published)")
        (HERE / "test" / "index.html").write_text(html)
        print(f"Wrote test/index.html ({len(html) // 1024} KB)")


if __name__ == "__main__":
    build()
