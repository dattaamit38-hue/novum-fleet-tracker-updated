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
         status="At sea from Punta Cardón to St. Charles, LA (sailed 15 Dec early; ETA SW Pass 20 Dec 10:00, St. Charles 20 Dec 23:00)",
         current="Master (15 Dec): 12°43.8'N 071°03.5'W, 1,532 nm to SW Pass, 12.6 kn made good, adverse weather; ETA SW Pass 20 Dec 10:00 LT. Ops update (15 Dec): sailed Cardón 15 Dec EAM, ETA St. Charles 20 Dec 23:00 LT. Punta Cardón: NOR 05 Dec; loading completed 14 Dec 07:48 LT. Discharge orders (Novum, 15 Dec): proceed to St. Charles, LA, window 20–22 Dec; earlier destination was Texas City",
         stops=[dict(port="Delaware", arr=None, dep=None, act="Port call", voy="", tbc=True,
                     note="Signal AIS 29 Nov: stopped in the Delaware River; departure time not reported"),
                dict(port="PuntaCardon", arr="2026-12-05T12:00", etb="2026-12-10T16:00", dep="2026-12-15T04:00", est_dep=True,
                     act="Load", voy="26DPP170", tbc=True,
                     note="NOR Cardón 05 Dec (AGW, TBC); ETB 10 PM; ops update 11 Dec: loading to commence 11 Dec, "
                          "ETC/ETS 14 Dec; ops update 14 Dec: loading completed 14/0748LT, ETS 14 LPM (shown 18:00, est.)"),
                dict(port="StCharles", arr="2026-12-20T23:00", dep=None, act="Discharge", voy="26DPP170", tbc=True,
                     note="Discharge at St. Charles, LA (voyage orders, 15 Dec; was Texas City); window 20–22 Dec. Master (15 Dec): ETA SW Pass 20 Dec 10:00 LT; ops update (15 Dec): ETA St. Charles 20 Dec 23:00 LT; berth and ETB to follow from the agent")]),
    dict(name="MONTE TAMARO", imo="9393096", mmsi="636026194", flag="Liberia", year=2009, dwt=75.0, loa=229, beam=33,
         type="Panamax (LR1) tanker",
         # 10 Dec (operations update): all fast Punta Cardón 06 Dec AM, loaded 06-08 Dec, sailed 10 Dec 01:30 LT,
         # ETA Texas City 16 Dec. Cargo details stay in the internal page only.
         status="At sea, to Texas City: ETA Galveston pilot 16 Dec 11:00 (master), then anchor; berthing 17 Dec 10:00, discharge from about 14:00 to 20 Dec AM (inspector, 15 Dec)",
         current="Master (noon 15 Dec): 25°48.6'N 092°08.8'W, 266 nm to go, 11.8 kn made good; ETA Galveston pilot 16 Dec 11:00 LT (inspector had 09:00). Sailed Punta Cardón 10 Dec 01:30 LT; inspector (14 Dec): AIS ETA Texas City area 16 Dec 08:33 LT, berthing expected 17 Dec AM (per agent), discharge laydays 16–18 Dec; noon 14 Dec 23°42.6'N 087°15.7'W, 12.2 kn made good, 560 nm to go (SE 6, sea SE 5); ETA Galveston pilot 16 Dec 09:00 LT (master, 14 Dec). Earlier: noon 13 Dec 21°16'N 084°52'W, 12.1 kn made good, 769 nm to go (NE 6); "
                 "ETA Texas City (Galveston pilot) 16 Dec 00:01 LT (master, 13 Dec), now about 16 Dec 08:00 (est.) after owners reported (13 Dec PM) a deviation of about 85 nm to the Mexican coast to land a crew member for urgent medical care, delay about 8 h; inspector (per agent, 13 Dec): berthing 17 Dec AM. Owners' broker, 14 Dec: crew member landed 13/2236LT, under way to Texas City from 23:00; ETA Texas City (Galveston pilot) 16 Dec 09:30 LT",
         stops=[dict(port="Jose", arr=None, dep="2026-12-02T16:00", act="Discharge", voy="", tbc=False,
                     note="Jose Terminal; ETS 02/1600LT (Novum, 01 Dec)"),
                dict(port="PuntaCardon", arr="2026-12-03T21:00", etb="2026-12-06T08:00", dep="2026-12-10T01:30", act="Load",
                     voy="26DPP154", tbc=False,
                     note="Arrived Cardón 03/2100LT; all fast 06 AM; loading 06/2036LT to 08 Dec; sailed 10/0130LT"),
                dict(port="TexasCity", arr="2026-12-16T11:00", etb="2026-12-17T10:00", dep="2026-12-20T12:00", est_dep=True, act="Discharge", voy="26DPP154", tbc=True,
                     note="ETA Galveston pilot 16 Dec 09:00 LT (master's daily, 14 Dec; owners via broker, 14 Dec: 09:30), after a deviation toward Mexico on 13 Dec to land a sick crew member (altered course 14:30, crew member landed 22:36, under way 23:00 LT). Before that: ETA Galveston pilot 16 Dec 00:01 LT (master's daily, 11–13 Dec; load port agent's SOF says 16/0130LT); "
                          "inspector, per agent (11 and 13 Dec): in the Texas City area early 16 Dec, berthing 17 Dec AM (TBC). Inspector (15 Dec 15:50Z): pilot station 16 Dec 09:00, anchor to await terminal readiness; berthing 17 Dec 10:00; discharge from about 14:00, completing the morning of 20 Dec (departure shown 20 Dec 12:00, est.); daylight-restricted inbound 07:30–18:00")])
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
    "Aguirre":  ("Aguirre (Jobos Bay), PR", 17.95, -66.22),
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
    ("Jose", "PuntaCardon"): [(10.11, -64.85), (10.4, -64.95), (10.6, -65.6), (10.9, -66.6), (11.0, -67.5),
                              (11.3, -68.3), (11.75, -68.9), (12.0, -69.4), (12.35, -69.9), (12.3, -70.25),
                              (11.9, -70.35), (11.62, -70.22)],
})


# ----------------------------------------------------------------------------- position list itineraries
# Novum position list (data/positions.xlsx, "Remarks" column). Where a vessel is listed here, these calls replace
# the IMOS ones ahead of the report; the IMOS origin (last port sailed) is kept. Times are local time as written:
# AM=08:00, PM=16:00, LPM=18:00, EAM=04:00, Noon=12:00. "(IMOS)" marks a time the list doesn't give, taken from IMOS.
# arr/dep None: worked out at 12 kn from the next/previous call.
POSLIST_DATE = "14 Dec 2026"
POSLIST = {
    "ASOPOS": [
        dict(port="Guayanilla", arr="2026-12-05T18:00", dep="2026-12-08T08:00", act="Discharge",
             voy="26DPP141", tbc=False, note="Discharged full cargo at CORCO; ETS Guayanilla 08 AM (07 Dec list)"),
        dict(port="NYH", arr="2026-12-13T18:36", etb="2026-12-16T06:00", dep="2026-12-18T10:00", act="Load", voy="26DPP165", tbc=True,
             note="Jones Act waiver obtained; arrived Ambrose Pilot Station 13/1836LT, NOR tendered; anchored Ambrose outer anchorage 13/1930LT. "
                  "Loads at IMTT Bayonne: ETB 16/0600LT, ETS NY 18/1000LT (14 Dec list); agent: berths after the vessel now at the berth sails (ETD 15 PM); "
                  "after loading shifts to Stapleton anchorage for provisions (2–3 h)"),
        dict(port="Guayanilla", arr="2026-12-23T16:00", dep=None, act="Discharge", voy="26DPP165", tbc=True,
             note="ETA Guayanilla 23 PM (list; ETS not given, worked out from the San Juan ETA)"),
        dict(port="SanJuan", arr="2026-12-26T08:00", dep="2026-12-26T12:00", act="Discharge", voy="26DPP165", tbc=True,
             note="ETA San Juan 26 AM; open San Juan 26 Dec (TBC, shown at noon)")],
    "VALLE BIANCA": [
        dict(port="BarraNorte", arr="2026-12-05T04:32", dep="2026-12-05T10:32", act="Transit", voy="26DPP132", tbc=False,
             note="Amazon bar outbound (IMOS time)"),
        dict(port="Guayanilla", arr="2026-12-10T10:00", etb="2026-12-11T12:00", dep="2026-12-13T08:00", act="Discharge",
             voy="26DPP132", tbc=False, note="Arrived Guayanilla 10/1000LT; ETB 11/1200LT (list); ETS 13/0800LT"),
        dict(port="SanJuan", arr="2026-12-13T20:24", etb="2026-12-14T12:00", dep="2026-12-16T08:00", act="Discharge", voy="26DPP132", tbc=True,
             note="Arrived San Juan (EOSP) 13/2024LT, NOR tendered, drifting from 20:36 awaiting berth (master). San Juan Bay Pilots allow her in by daylight only "
                  "(faulty engine-control module); Coast Guard approval given 14 Dec and she heads inbound with the pilot 14/1100LT (agent, 14 Dec 14:14Z); "
                  "list: ETB 14/1200LT (TBC, after passenger ships), ETS San Juan 16 AM"),
        dict(port="StEustatius", arr="2026-12-17T09:00", dep="2026-12-19T12:00", act="Load", voy="26DPP173", tbc=True,
             note="Master (16 Dec 02:51Z): best ETA St. Eustatius 17 Dec 09:00 LT, wsnp, subject to departure from San Juan; loads there (voyage orders 26DPP173), then to Balboa, Panama, for orders (Panama agent's pre-arrival notes point to a terminal at Taboguilla, Pacific side). List: ETA 17 AM; ETS 19 Noon. Novum (14 Dec): no discharge at St. Eustatius; the cargo is commingled there and carried on for delivery in Panama"),
        dict(port="Cristobal", arr="2026-12-23T05:00", dep=None, act="Transit", voy="26DPP132", tbc=True,
             note="ETA Cristobal 23/0500LT (TBC); Panama Canal transit (2 days allowed)"),
        dict(port="Balboa", arr="2026-12-25T16:00", dep="2026-12-28T12:00", act="Port call", voy="26DPP132", tbc=True,
             note="ETA Balboa 25 PM (TBC, allowing 2 days at the canal); open Balboa 28 Dec (TBC, shown at noon)")],
    "VALVERDE": [
        dict(port="Dongying", arr="2026-12-28T09:00", dep="2026-12-30T08:00", act="Discharge", voy="26DPP142", tbc=True,
             note="ETA Dongying 28 Dec 0900LT, berthing TBC; ETS 30 AM (earliest)"),
        dict(port="Dalian", arr="2026-12-30T16:00", dep="2026-12-31T12:00", act="Bunkers", voy="26DPP142", tbc=True,
             note="To bunker at Dalian after discharge: ETA 30 PM; open Dongying 31 Dec (TBC, shown at noon)")],
    "XANTHOS": [
        dict(port="Manaus", arr="2026-12-04T13:00", dep=None, act="Discharge", voy="26DPP129", tbc=False,
             note="Discharge and tank preparation completed at Manaus"),
        dict(port="Itacoatiara", arr="2026-12-09T16:00", dep="2026-12-16T23:00", act="Load", voy="26DPP150", tbc=True,
             note="Loading at Itacoatiara (anchorage) since 10/0648LT; ETC 16 Dec 02:00 LT (master's SOF, 15 Dec 22:12Z; earlier 16 AM; list had 16 PM); agent (15 Dec, report #11): ETS 16 PM, river pilots booked for 16/2300LT (wp/agw); cleared for Guayanilla"),
        dict(port="BarraNorte", arr="2026-12-19T08:00", dep="2026-12-19T08:00", act="Transit", voy="26DPP150", tbc=False,
             note="Tidal window at Barra Norte 19 AM (earliest departure)"),
        dict(port="Guayanilla", arr="2026-12-27T04:00", dep="2026-12-29T08:00", act="Discharge", voy="26DPP150", tbc=True,
             note="ETA Guayanilla 27 EAM (TBC); ETS 29 AM"),
        dict(port="SanJuan", arr="2026-12-29T16:00", dep="2026-12-31T12:00", act="Discharge", voy="26DPP150", tbc=True,
             note="Given as 'ETS San Juan 29/PM', read as ETA San Juan 29 PM; open Guayanilla 31 Dec (TBC)")],
    "VICTORY": [
        dict(port="StJames", arr="2026-11-29T19:00", dep="2026-12-06T09:54", act="Load", voy="26DPP157", tbc=False,
             note="Loaded; departed St. James 06/0954LT"),
        dict(port="Palenque", arr="2026-12-11T19:00", etb="2026-12-15T11:00", dep="2026-12-16T16:00", act="Discharge", voy="26DPP157", tbc=True,
             note="EOSP 11/1800LT, arrived RV position off Palenque 11/1900LT, internal transfer 11/2200LT to 12/1324LT (master). Berthing planned 13/0800LT "
                  "was called off: pilot boarded 13/0900LT but judged the SBM approach unsafe. Weather expected to improve from 15/0200LT (master, via agent 14 Dec); "
                  "list: pilot on board 15/0900LT subject to weather, ETS 16 PM (earliest)"),
        dict(port="Galveston", arr="2026-12-21T16:00", dep=None, act="Load", voy="26DPP172", tbc=True,
             note="Next voyage: ETA Galveston 21 PM (ETS not given, worked out from the Barra Norte ETA)"),
        dict(port="BarraNorte", arr="2027-01-04T08:00", dep=None, act="Transit", voy="26DPP172", tbc=True,
             note="ETA Barra Norte 04 Jan AM"),
        dict(port="Manaus", arr="2027-01-07T16:00", dep="2027-01-17T16:00", act="Discharge / load", voy="26DPP172", tbc=True,
             note="ETA Manaus 07 Jan PM (discharge); ETS Manaus 17 Jan PM (load)"),
        dict(port="Guayanilla", arr="2027-01-25T08:00", dep=None, act="Discharge", voy="26DPP172", tbc=True,
             note="ETA Guayanilla 25 Jan AM; list still gives open Guayanilla 23 Jan (TBC)")],
    "HIGH CHALLENGE": [
        dict(port="Valencia", arr="2026-12-09T16:00", etb="2026-12-11T08:00", dep="2026-12-13T09:00", act="Discharge",
             voy="26DPP151", tbc=False, note="Arrived Valencia 09/1600LT; all fast TEPSA berth 12/0730LT; discharge 12/1624LT to 13/0606LT (completed); sailed 13/1024LT (master's SOF)"),
        dict(port="Barcelona", arr="2026-12-14T00:24", dep="2026-12-16T04:00", act="Discharge", voy="26DPP151", tbc=True,
             note="Arrived Barcelona 14/0024LT, NOR tendered; all fast pier 26A 14/0324LT (master); ETS 16 EAM (list and agent; master's noon report 14 Dec: ETD 15/2000LT). "
                  "Next voyage: load Barcelona, discharge Skikda (TBC); redelivery to owners on/around 23–24 Dec; open Barcelona 16 Dec (TBC)")],
    "ATA VOYAGER": [
        dict(port="Georgetown", arr="2026-12-06T20:00", dep="2026-12-09T08:00", act="Discharge", voy="26DPP158", tbc=False,
             note="Discharged at Georgetown; ETS 09 AM (07 Dec list)"),
        dict(port="StCroix", arr="2026-12-12T09:30", dep="2026-12-14T21:00", act="Load", voy="26DPP160", tbc=False,
             note="EOSP St. Croix 12/0930LT; all fast Ocean Point dock 13/0042LT; loading from 13/1300LT; list (14 Dec): ETC 14/0630LT, ETS 14/1800LT; "
                  "agent (14 Dec 11:41Z): ETC 14/1230LT, ETD 14/1630LT (stc)"),
        dict(port="Antigua", arr="2026-12-15T22:00", etb="2026-12-16T08:00", dep="2026-12-16T20:00", act="Discharge", voy="26DPP160", tbc=True,
             note="Discharges part cargo for Monarca 1 at Antigua. List: ETA 15/1600LT, ETS 16/2000LT; master's ETA 15/1800LT, revised 15/2100LT for adverse weather (15 Dec 11:20Z). "
                  "Antigua agent (14 Dec): daylight restriction, so no berthing on arrival; berthing the morning of 16 Dec (time TBC, shown 08:00)"),
        dict(port="Georgetown", arr="2026-12-20T04:00", dep="2026-12-21T12:00", act="Discharge", voy="26DPP160", tbc=True,
             note="ETA Georgetown 20 EAM; open Georgetown 21 Dec (TBC, shown at noon)")],
    "MONARCA 1": [
        dict(port="VreedEnHoop", arr="2026-12-07T12:00", etb="2026-12-10T14:30", dep="2026-12-13T08:00", act="Discharge",
             voy="26DPP143", tbc=False, note="At anchor Georgetown; ETB Vreed en Hoop 10/1430LT"),
        dict(port="Georgetown", arr="2026-12-11T18:00", dep="2026-12-12T17:00", act="Discharge", voy="26DPP143", tbc=False,
             note="Shifted from Vreed en Hoop to the Kingston berth, Georgetown, for the rest of the discharge; sailed 12 Dec"),
        dict(port="Guayanilla", arr="2026-12-17T14:30", dep="2026-12-18T16:00", act="Load", voy="26DPP161", tbc=True,
             note="Change of plan (Novum to master, 15 Dec 14:08Z): deviate to Guayanilla at max speed to load, in place of Antigua (was ETA Antigua 16/1500LT master, 16/1800LT list). "
                  "Master (15 Dec 15:08Z): ETA Guayanilla 17 Dec 13:30; noon report 15 Dec: 17 Dec 14:30 (read as local). USCG to attend Friday 18 Dec (Novum). Loading window 16–18 Dec; loads at the barge pier (small vessel); agent Ayacol. Departure shown 18 Dec 16:00 (est.); voyage reference TBC"),
        dict(port="Aguirre", arr="2026-12-18T22:00", dep=None, act="Discharge", voy="26DPP161", tbc=True,
             note="Discharge at Aguirre, PR (Novum to master, 15 Dec 17:04Z; arrival shown 18 Dec 22:00, est.); on or about 17–18 Dec basis loading; up to 3 cargo lifts in a row between Guayanilla and Aguirre/San Juan, depending on weather. Aguirre approved with 2 assist tugs (15 Dec). The earlier plan (Antigua load, then Georgetown 21 Dec) is superseded")],
}
POSLIST_OPEN = {}   # where emails since the list change the open position / date (list text otherwise)
POSLIST_STATUS = {   # where the list's remarks (and agents' updates) say more than the times do
    "ASOPOS": "At anchor, Ambrose outer anchorage, New York (arrived 13 Dec 18:36, NOR tendered); ETB IMTT Bayonne Pier 5C tentatively 16 Dec PM, after the vessel at the berth sails (ETD 16 AM; agent, 15 Dec)",
    "VALLE BIANCA": "Discharging at San Juan, Pier D (from 14 Dec 16:30); ETC 15 Dec 23:59 at present rate (master), ETD 16 Dec early (est.); Coast Guard departure clearance pending the class survey report",
    "VALVERDE": "At sea, North Pacific, to Dongying (ETA 28 Dec 09:00)",
    "XANTHOS": "At Itacoatiara anchorage (loading; ETC 16 Dec 02:00 (master); pilots booked for departure 16 Dec 23:00; next port Guayanilla)",
    "VICTORY": "Drifting off Palenque, awaiting weather: mooring postponed (waves above 1.8 m, terminal limit 1.5 m); forecast within limits about 17 Dec 08:00, pilot and mooring times unconfirmed",
    "HIGH CHALLENGE": "At Barcelona, pier 26A: discharge completed 15 Dec 15:36; bunkering; stays alongside for residue disposal (slop trucks 16 Dec 06:00, sludge barge about 08:00), so departure 16 Dec, shown 12:00 (est.); then loads at another Barcelona terminal for Skikda",
    "ATA VOYAGER": "At sea, St. Croix to Antigua (sailed 14 Dec 21:00); ETA Antigua 15 Dec 22:30 (master); anchor, then berth Sea Island Jetty 16 Dec 08:00 (pilot confirmed)",
    "MONARCA 1": "At sea: deviated to Guayanilla, PR, to load (Novum, 15 Dec; was bound for Antigua); ETA Guayanilla 17 Dec 14:30 (master's noon report, 15 Dec); USCG attendance 18 Dec; then discharge at Aguirre, PR",
}
POSLIST_NOTES = [
    ("ASOPOS", "Asopos: next voyage 26DPP165: arrived NYH (Ambrose Pilot Station) 13 Dec 18:36 LT, NOR tendered; anchored Ambrose outer anchorage 19:30 (master). Agent (14 Dec): waiting for a berth at IMTT Bayonne, behind the vessel now there (ETD 16 AM per agent 14 Dec 22:20Z, earlier 15 PM); list: ETB 16/0600LT (now shown 16 Dec 10:00, est.), ETS NY 18/1000LT; master's port log (14 Dec): expected pilot on board 15 Dec 22:45 LT; after loading she shifts to Stapleton anchorage for 2–3 h for provisions. Guayanilla ETA 23 PM; San Juan ETA 26 AM; open San Juan 26 Dec (TBC, shown at noon)."),
    ("VALLE BIANCA", "Valle Bianca: discharged at Guayanilla (all fast 11 Dec 10:36, completed 12/1736LT), sailed 13 Dec. Arrived San Juan 13/2024LT, NOR tendered, drifting. San Juan Bay Pilots allow her in by daylight only (engine-control fault); agent 14 Dec 14:14Z: Coast Guard approval given, inbound with the pilot 14/1100LT; first line ashore 11:54, all fast 14/1225LT (agent). Discharge cleared to start. Agent: ETC 15 AM, ETD 15 AM (list had ETS 16 AM); master (15 Dec): ETC 15/2359LT at the present rate, so ETD shown 16 Dec 04:00 (est.); St. Eustatius 17 AM to 19 Noon (no discharge there: cargo commingled and carried on to Panama, Novum 14 Dec); Cristobal 23/0500LT (TBC); Balboa 25 PM (TBC, allowing 2 days at the canal); open Balboa 28 Dec (TBC)."),
    ("VALVERDE", "Valverde: at sea, North Pacific; ETA Dongying 28 Dec 09:00, berthing TBC; ETS 30 AM (earliest); then bunkers at Dalian (ETA 30 PM); open Dongying 31 Dec (TBC)."),
    ("VICTORY", "Victory: arrived RV position off Palenque 11 Dec 19:00 (master's SOF); internal transfer 11/2200LT to 12/1324LT; berthing planned 13 Dec 08:00 was called off for weather (pilot boarded 09:00 but judged the SBM approach unsafe). Master (via agent, 14 Dec): conditions expected to improve from 15 Dec 02:00 LT; list: pilot on board 15/0900LT subject to weather, ETS 16 PM (earliest); terminal (via agent, 14 Dec) wants pilot boarding 15 Dec 02:00 LT, pending Novum's approval; master has no objection, weather permitting, and asks for a confirmed time. Repeat cargo sampling at the RV position 14 Dec 15:00 LT. Later (agent, 14 Dec 20:07Z): local authorities say the 15 Dec 02:00 window is probably gone (NE–E 13–21 kn, seas about 2 m, short period); best window now 16 Dec 15:00–20:00 LT, tentative; master agrees (20:52Z). Berthing was shown 16 Dec 15:00 (est.). Agent (15 Dec 00:58Z): mooring postponed, waves above 1.8 m vs terminal limit 1.5 m; forecast within limits about 17 Dec 08:00 LT (pilot and mooring times unconfirmed); berthing now shown 17 Dec 08:00 (est.) and later calls move back accordingly. Next voyage 26DPP172: Galveston 21 PM, Barra Norte 04 Jan AM, Manaus 07 Jan PM (discharge) to 17 Jan PM (load), ETA Guayanilla 25 Jan AM; list gives open Guayanilla 23 Jan (TBC)."),
    ("HIGH CHALLENGE", "High Challenge: discharged at Valencia (12/1624LT to 13/0606LT), sailed 13/1024LT. Barcelona: arrived 14/0024LT, NOR tendered; all fast pier 26A 14/0324LT; discharge commenced 14/0812LT. discharge completed 15/1536LT (SOF; ETC had been 14:00, then 15:30, then 16:00); ETS 16 EAM (list and agent, subject to bunkers/residue disposal; master's noon report 14 Dec: ETD 15/2000LT; owners' side: ETD 15 PM). Next voyage (Novum, 15 Dec, AGW): load Barcelona about 18–20 Dec, ETS 20 Dec; ETA Skikda 21 Dec, ETS 23–24 Dec; redelivery on departure Skikda. Master relieved at Barcelona 14 Dec (change of command). Redelivery to owners on/around 23–24 Dec; open Barcelona 16 Dec (TBC)."),
    ("XANTHOS", "Xanthos: loading at Itacoatiara anchorage since 10 Dec (commenced 06:48 LT); ETC 16 AM (master's SOF, 15 Dec; list had 16 PM); ETS Ita 16 PM, pilots booked 16/2300LT (agent, 15 Dec; list had 17 PM); vessel cleared for Guayanilla (Novum, 15 Dec); earliest departure for the Barra Norte tidal window 19 AM; Guayanilla 27 EAM (TBC) to 29 AM; then San Juan, given as 'ETS San Juan 29/PM' and read as the ETA. Open Guayanilla 31 Dec (TBC)."),
    ("ATA VOYAGER", "Ata Voyager: all fast Ocean Point dock, St. Croix, 13 Dec 00:42 LT; loading from 13/1300LT. List (14 Dec): ETC 14/0630LT, ETS 14/1800LT; agent (14 Dec 16:41Z): ETC 14/1600LT, ETD 14/1900LT (both stc; agent's time shown); master's noon report 14 Dec: ETD 14/2000LT. Loading completed 14/1548LT (inspector, per terminal); sailed 14/2100LT (agent's final times). Antigua (part cargo for Monarca 1): list ETA 15/1600LT, master's ETA 15/1800LT, now 15/2100LT (adverse weather, 15 Dec); Antigua agent: daylight restriction, so she berths the morning of 16 Dec (time TBC); ETS Antigua 16/2000LT. ETA Georgetown 20 EAM; open Georgetown 21 Dec (TBC)."),
    ("MONARCA 1", "Monarca 1: completed discharge at Vreed en Hoop and Kingston (Georgetown); departed 12/1845LT (26DPP143). Next voyage was to load at Antigua (from Ata Voyager; ETA 16/1500LT master, 16/1800LT list), then Georgetown 21 AM. Changed 15 Dec (Novum to master, 14:08Z): deviate at max speed to Guayanilla, PR, to load (barge pier; arrival about 17 Dec AM, est.), then discharge at Aguirre and/or San Juan, PR, possibly up to 3 lifts in a row depending on weather. Master (15 Dec 15:08Z): ETA Guayanilla 17 Dec 13:30. Novum (17:04Z): load at Guayanilla, discharge at Aguirre. The Trinidad agent is also looking at another STS with Ata Voyager off Trinidad (approvals expected before Christmas; no date)."),
]


# Latest noon reports from the vessels (Outlook, 10 Dec 2026). Times UTC; positions as reported.
# eta: the master's own ETA for the next port, local time as written in the report.
NOON_REPORTS = {
    "ASOPOS": dict(time="2026-12-15T17:00:00Z", lat=40.512, lon=-73.670, sog=0.0, hdg=None, cond="Ballast", where="At anchor, Ambrose outer anchorage, New York (master's noon report 15 Dec; pilot on board scheduled 16 Dec AM)",
                   eta="ETB IMTT Bayonne Pier 5C tentatively 16 Dec PM (agent, 15 Dec 21:44Z; shown 16:00, est.)", eta_iso="2026-12-16T16:00", eta_port="NYH", eta_kind="ETB"),
    "VALLE BIANCA": dict(time="2026-12-11T16:00:00Z", lat=17.983, lon=-66.750, sog=0.0, hdg=67, cond="Laden", where="In port, Guayanilla (berth 4)"),
    "VALVERDE": dict(time="2026-12-15T23:00:00Z", lat=21.371, lon=-171.993, sog=13.1, hdg=None, cond="Laden", where="At sea, North Pacific (3,953 nm to go; noon 15 Dec 12:00 ship's time, read as GMT-11; master's ETA notice)",
                     eta="Dongying 28 Dec 09:00 LT / 01:00 UTC, wsnp; berthing TBC (master, 15 Dec)", eta_iso="2026-12-28T09:00", eta_port="Dongying"),
    "VICTORY": dict(time="2026-12-15T16:00:00Z", lat=18.128, lon=-70.053, sog=0.0, hdg=None, cond="Laden", where="Drifting at Palenque OPL, awaiting weather (master's noon report 15 Dec)",
                    eta="Berthing Palenque about 17 Dec 08:00 LT, when waves should be within the terminal limit (agent, 15 Dec; unconfirmed)", eta_iso="2026-12-17T08:00", eta_port="Palenque", eta_kind="ETB"),
    "HIGH CHALLENGE": dict(time="2026-12-12T11:00:00Z", lat=39.404, lon=-0.260, sog=0.0, hdg=None, cond="Laden", where="Alongside TEPSA berth, Valencia",
                           eta="ETD Valencia 13 Dec 09:00 LT (master)", eta_iso="2026-12-13T09:00", eta_port="Valencia", eta_kind="ETD"),
    "ATA VOYAGER": dict(time="2026-12-15T16:00:00Z", lat=17.062, lon=-63.173, sog=None, hdg=None, cond="Laden", where="Caribbean Sea, St. Croix to Antigua, 75 nm to go (noon report 15 Dec)",
                        eta="Antigua 15 Dec 22:00 LT (master's noon report, 15 Dec)", eta_iso="2026-12-15T22:00", eta_port="Antigua"),
    "MONARCA 1": dict(time="2026-12-15T16:00:00Z", lat=13.853, lon=-61.287, sog=8.5, hdg=None, cond="Ballast", where="At sea, bound for Guayanilla after the 15 Dec deviation; 397 nm to go (master's noon report 15 Dec, 12:00 LT)",
                      eta="Guayanilla 17 Dec 14:30 LT (master's noon report, 15 Dec)", eta_iso="2026-12-17T14:30", eta_port="Guayanilla"),
    "XANTHOS": dict(time=None, eta="Guayanilla 26 Dec 16:00 LT (master, 9 Dec; tentative)", eta_iso="2026-12-26T16:00", eta_port="Guayanilla"),
}

# Agents' latest ETB / ETS (Outlook, 10-11 Dec 2026). Local times. Only what agents (or port updates sent to them)
# state; anything not given stays as in the position list. berthed = actual all-fast; etc = completion if given.
AGENT_UPDATES = {
    ("VALLE BIANCA", "Guayanilla"): dict(berthed="2026-12-11T10:36", etc="2026-12-12T17:36", ets="2026-12-13T07:00", source="Agent Ayacol, 13 Dec 01:23Z; master, 13 Dec 01:38Z",
        note="Drifted off Guayanilla from 10 Dec 10:18; pilot on board 11 Dec 09:18; all fast berth no. 4 at 10:36 LT; "
             "hoses connected and NOR accepted 16:00; discharge commenced 11/2212LT (after cargo clearance); discharge suspended several times at shore's request on 12 Dec; discharge completed 12/1736LT (agent; ETC had been 13:30, then 17:30). Agent: she then shifts forward along the berth for bunkers, pilot, tug and line handlers set for 12/2030LT. Agent (12 Dec night): tank inspection 17:42–18:54, calculations to 19:24, cargo documents 19:42, shifting forward 21:00; ETD Guayanilla 13/0700LT"),
    ("VALLE BIANCA", "SanJuan"): dict(berthed="2026-12-14T12:25", etc="2026-12-15T23:59", ets="2026-12-16T04:00", ets_est=True, source="Master's port log, 15 Dec 02:38Z; agent Ayacol (San Juan), 14 Dec 16:28Z, 14:14Z and 13 Dec 17:17Z",
        note="Agent: pilot boarding first secured for 13/2100LT (barge at the berth due out 20:00), then 13/2200LT. Latest (13 Dec 17:17Z): San Juan Bay Pilots "
             "imposed a daylight-only restriction because of a faulty module that could affect engine control when berthing; service tentatively "
             "14 Dec about noon, after passenger-ship traffic; agent to confirm the new inbound window (TBC). Master: EOSP San Juan 13/2024LT, NOR tendered; drifting from 20:36, NOR re-tendered (14 Dec 00:41Z) and again 14/0001LT. Agent (14 Dec 14:14Z): Coast Guard approval just given; she heads inbound with the pilot 14/1100LT. First line ashore 14/1154LT; all fast 14/1225LT (agent and master). Novum gave the go-ahead to discharge. Agent (14 Dec 16:28Z): ETC 15 AM, ETD 15 AM, to be confirmed once discharge starts (shown 08:00, est.; list had ETS 16 AM). Master's port log (14 Dec 21:35Z): NOR accepted 14:45, hose connected 16:00, discharge commenced 14/1630LT at Pier D. Agent (14 Dec 21:46Z): Coast Guard Captain of the Port order required at least three tugs inbound; discharge proceeding as scheduled; final Coast Guard clearance for departure still pending review of the class survey report. Master (15 Dec 02:38Z): discharge suspended 19:24 to 20:18 for line displacement at shore request; ETC at the present rate 15 Dec 23:59 LT, later than the agent\'s ETC/ETD 15 AM; departure now shown 16 Dec 04:00 (est.). Master\'s port log (15 Dec 12:02Z): ETC 15/2359LT at present rate reconfirmed; discharge briefly suspended 14/1924 to 2018LT at shore request for line displacement. Master (15 Dec 17:02Z): completing discharge about midnight; bunkers (LSMGO only at San Juan) not yet started. Novum (15 Dec): bunkers at Cristobal/Balboa after loading at St. Eustatius; possible next voyage Bayovar to Dongying (not confirmed). Voyage orders 26DPP173 (Novum, 15 Dec 21:38Z and 23:27Z): on departure proceed at 12 kn to St. Eustatius to load, then to Balboa, Panama, for orders; no laycan dates in the orders. Master (16 Dec 02:51Z): ETA St. Eustatius 17/0900LT subject to departure from San Juan; no completion or departure times reported yet"),
    ("MONARCA 1", "VreedEnHoop"): dict(berthed="2026-12-10T16:36", etc="2026-12-11T04:42", ets="2026-12-11T16:42",
        source="Master's partial SOF and departure report, 11 Dec",
        note="All fast 10 Dec 16:36; discharge 10/1800 to 11/0442LT (completed); shifts to the Kingston berth, Georgetown: "
             "pilot on board 11/1624LT, unberthed 11/1642LT"),
    ("HIGH CHALLENGE", "Valencia"): dict(berthed="2026-12-12T07:30", etc="2026-12-13T06:06", ets="2026-12-13T10:24", source="Master's SOF, 13 Dec 11:07Z; agent Alfaship, 13 Dec 11:35Z",
        note="Anchored Valencia south anchorage S7 09/1712LT (NOR tendered; re-tendered daily at 00:01); pilot on board 12/0606LT, "
             "all fast TEPSA berth 12/0730LT, NOR re-tendered on all fast. Arm connected 15:24, NOR accepted 15:42, discharge commenced 12/1624LT. Short stop 17:00–17:12 for line displacement. Discharge completed 13/0606LT (shore stop; agent and master). Hoses off 08:18, documents signed 08:30; pilot on board 10:00, all lines on board 10:24 LT; pilot away 10:42; COSP 12:00 LT (master's SOF)"),
    ("VICTORY", "Palenque"): dict(etb="2026-12-17T08:00", source="Agent, 15 Dec 00:58Z; agent, 14 Dec 20:07Z and 18:44Z; master, 14 Dec 20:52Z and 17:41Z; agent, 13 Dec",
        note="Internal transfer (drifting offshore) commenced 11/2200LT, completed 12/1324LT (master). Surveyors on board 16:18, sampling commenced 16:54 (master); NOR tendered, ready from 12/2200LT, re-tendered 13/0001LT; sampling completed 13/0036LT, surveyors disembarked 01:54 (master); Novum asked the master to let the cargo settle 10 h before sampling. The terminal has scheduled berthing 13 Dec 08:00 LT, subject to satisfactory lab results, weather and discharge authorization; pilot boards 08:30, second tug about the same time. Agent is watching the weather, which could affect mooring. Master, 13 Dec 07:43 LT: no update on pilotage yet and no reply by VHF. 13 Dec: sustained winds 25 kn and seas over 2 m off Punta Palenque at 09:24 LT; pilot boarded 09:00 LT but advised it was not safe to approach the SBM, so she stays in the drifting area. Agent (14:34Z): winds expected to ease late Mon 14 Dec; master proposes pilot boarding Tue 15 Dec 09:00 LT, subject to weather; conditions may worsen again that afternoon. Discharge still needs Novum's go-ahead. Master's noon report 13 Dec: still drifting, NE 5 and rough seas. Agent (14 Dec 12:42Z): master advises conditions off Punta Palenque should improve from 15 Dec 02:00 LT, possibly allowing a safe approach and mooring at the SBM; pilot boarding time still to be confirmed. Agent (14 Dec 11:36 LT): the terminal wants pilot boarding 15 Dec 02:00 LT, pending Novum's approval; master (14 Dec 17:41Z): no objection, subject to weather, asks for a confirmed pilot time. Repeat cargo sampling: surveyors to board at the RV position 14 Dec 15:00 LT. Master's noon report 14 Dec: still drifting off Palenque. Agent (14 Dec 18:44Z): proceeding with arrangements for pilot boarding 15 Dec 02:00 LT. Agent (14 Dec 20:07Z): after review by the local authorities, that window may no longer be available (forecast NE–E 13–21 kn, ESE seas 1.9–2.1 m at 8 s, making the approach, tugs and mooring at the SBM harder); they see Wed 16 Dec 15:00–20:00 LT as the most favourable window, tentative and subject to the low-pressure system over the North Atlantic. Master (14 Dec 20:52Z): agrees and supports berthing from 16 Dec 15:00 LT. Berthing shown 16 Dec 15:00 (est.; window 15:00–20:00, tentative). Master's SOF (14 Dec 22:53Z): surveyors on board 14/1548LT, re-sampling 16:24 to 18:06, surveyors off 18:54; awaiting weather permission. Novum (14 Dec 22:44Z) agreed to proceed with berthing arrangements, weather and pilot permitting. Agent (15 Dec 00:58Z): the terminal postponed the mooring; the launch crew measured waves above 1.8 m against the terminal\'s 1.5 m limit; latest forecast brings conditions within the limit about 17 Dec 08:00 LT; pilot boarding and mooring times unconfirmed. Berthing now shown 17 Dec 08:00 (est.). Master\'s SOF (15 Dec 04:31Z): NOR re-tendered 15/0001LT; still awaiting weather. Master (15 Dec 11:34Z): at the drifting position wind N–NE 25–27 kn, waves 3.0 m. Novum (15 Dec 17:06Z): next Manaus load planned at a Manaus terminal, intended laycan 8–11 Jan 2027, ETA TBC. Agent (15 Dec 19:27Z): berthing still on hold for weather; forecast improvement from about 17 Dec 08:00 LT remains provisional; no pilot or berthing time confirmed. Manaus terminal (15 Dec 22:14Z): Victory accepted for the January load (laycan 8–11 Jan intended)"),
    ("ATA VOYAGER", "StCroix"): dict(berthed="2026-12-13T00:42", etc="2026-12-14T15:48", ets="2026-12-14T21:00",
        source="Agent Seaport final times, 15 Dec 14:54Z; agent Seaport, 14 Dec 16:41Z and 11:41Z; master's noon report, 14 Dec; inspector, 14 Dec 01:31Z; agent Seaport, 13 Dec 21:51Z and 11:24Z; master's re-tendered NOR, 13 Dec 05:04Z",
        note="EOSP 12/0930LT, drifting off St. Croix awaiting berth. Terminal (confirmed by the agent, 12 Dec): berthing 14 Dec at dock 9 "
             "(earlier: late PM Monday 14 Dec; berth time shown 18:00, est.). Master's noon report 12 Dec: ETD St. Croix 16/0001LT. Berthed earlier than planned: NOR re-tendered on all fast at the Ocean Point terminal 13/0042LT (master). Agent (13 Dec 11:24Z): alongside dock 8, paperwork and hose connection done, awaiting client approval to start loading; ETC 15 PM, ETD 15 LPM (subject to change; master's earlier ETD 16/0001LT). Inspector (13 Dec 17:35Z): loading commenced 13/1300LT. Master's noon report 13 Dec: ETD 14/1800LT, earlier than the agent's 15 LPM; the agent's time is kept until it is confirmed. Agent (13 Dec 21:51Z): ETC 14 AM, ETD 14 AM (stc; shown 08:00, est.); loading briefly stopped for line verification. Next port St. John's, Antigua (discharge orders issued 13 Dec). Inspector (14 Dec 01:31Z, per terminal): ETC 14/0630LT. Novum (14 Dec): after Antigua, proceed at full speed to Georgetown. Agent (14 Dec 11:41Z): loading suspended 13/1730LT for line verification, then resumed; still loading 14/0736LT; ETC 14/1230LT, ETD 14/1630LT (both stc); port clearance submitted, pending approval. Agent (14 Dec 16:41Z): ETC 14/1600LT, ETD 14/1900LT (stc). Master's noon report 14 Dec: ETD 14/2000LT. Inspector (14 Dec 21:05Z, per terminal): loading completed 14/1548LT. Agent final times (15 Dec 14:54Z): NOR accepted 13/0548LT; completed loading 14/1548LT; sailed (COSP) 14/2100LT; agent gives ETA Antigua 15/1800LT (master later revised to 15/2100LT for weather)"),
    ("ATA VOYAGER", "Antigua"): dict(etb="2026-12-16T08:00", source="Antigua agent, 15 Dec (pilot confirmed); Antigua agent, 14 Dec 14:44Z",
        note="Master's pre-arrival notice (14 Dec): tentative ETA 15/1800LT. Agent: she cannot berth on arrival because of daylight restrictions; berthing arranged for the morning of 16 Dec, time to follow from the pilot office (shown 08:00, est.). Agent (14 Dec 17:57Z): confirms no night berthing; asked for an updated ETA. Agent (14 Dec 19:05Z): she is scheduled to berth Wed 16 Dec, time to be advised. Master (15 Dec 11:20Z): ETA now 15 Dec 21:00 LT because of adverse weather; agent acknowledged; berthing still 16 Dec. Master\'s departure notice and noon report (15 Dec 17:17Z): cast off 14/2018LT, pilot off 20:48, sea passage from 21:00; noon 15 Dec 17°03.7\'N 063°10.4\'W, 75 nm to go, ETA Antigua 15/2200LT. Agent (15 Dec, 15:47 LT): pilot confirmed to berth her 16 Dec 08:00 at Sea Island Jetty; anchor on arrival; master gives ETA 15/2230LT and asks for two tugs because of weather. Bunkers (LSMGO) at Antigua; next port Georgetown. Another STS with Monarca 1 off Trinidad is being looked at (no date)"),
    ("MONARCA 1", "Georgetown"): dict(berthed="2026-12-11T17:36", etc="2026-12-12T04:18", ets="2026-12-12T17:12", source="Master's departure report, 13 Dec 00:21Z",
        note="Shifted from Vreed en Hoop: unberthed 11/1642LT, all fast at the Kingston terminal 11/1736LT, NOR "
             "accepted 17:36; discharge commenced 11/1918LT; completed 12/0418LT, documents signed 05:00. Departure report: hoses off 12/0500LT; pilot on board 17:00, unberthed 12/1712LT, departed 12/1845LT; next port Antigua, ETA 16/1800LT"),
    ("ASOPOS", "NYH"): dict(etb="2026-12-16T16:00", source="Agent Moran, 15 Dec 21:44Z; agent Moran, 14 Dec 22:20Z, 14:08Z and 12 Dec 21:16Z; position list, 14 Dec",
        note="Master: EOSP 13/1830LT, arrived Ambrose Pilot Station 13/1836LT, NOR tendered; anchored Ambrose outer anchorage 13/1930LT, NOR re-tendered (port log and arrival report, 14 Dec 01:00Z; passage 1,544 nm at 12.6 kn). Agent (final arrival message, 13 Dec 14:00Z): ETA Ambrose 13/1900LT noted; anchor or drift on arrival to await pilot instructions; terminal (IMTT) cannot yet give a berthing schedule; after loading she "
             "shifts to Stapleton anchorage; ETD New York TBC. Novum (12 Dec): berthing tentatively 15 Dec, pending terminal confirmation and "
             "shore tank analysis. Master's port log (14 Dec): expected pilot on board 15 Dec 22:45 LT. Agent (14 Dec 14:08Z): anchored to await berth availability at IMTT Bayonne; the terminal schedules her after the vessel at the berth sails (ETD 15 PM); after loading she shifts to Stapleton anchorage, where provisions are delivered; ETD New York TBC. Berthing shown 16 Dec 06:00 (position list, 14 Dec). Agent (14 Dec 22:20Z): the vessel at the berth now has ETD 16 AM (was 15 PM); Asopos berths after her at IMTT Bayonne Pier 5C (starboard side to); shown 16 Dec 10:00 (est.) in place of the list\'s 06:00; then Stapleton anchorage; ETD New York TBC. Master\'s port log (15 Dec 01:01Z): still at Ambrose outer anchorage awaiting berth; ET pilot on board 16 Dec AM (TBC). Master (15 Dec 05:01Z): NOR re-tendered at Ambrose outer anchorage 15/0001LT. Agent (15 Dec 13:28Z): still at Ambrose anchorage; terminal schedules her after the vessel at the berth sails (ETD 16 AM); after loading she shifts to Stapleton anchorage; ETD New York TBC. Master\'s port log (15 Dec 13:13Z): ET pilot on board 16 Dec AM (TBC). Master\'s noon report (15 Dec): pilot on board scheduled 16 Dec AM. Agent (via Novum, 15 Dec 20:43Z): per the terminal, she loads at two docks (a shift in port). Agent (15 Dec 21:44Z): tentative ETB IMTT Bayonne Pier 5C 16 Dec PM (shown 16:00), pending final confirmation, after the vessel at the berth sails (ETD 16 AM); then Stapleton anchorage; ETD New York TBC. Master\'s port log (16 Dec 01:37Z): still at Ambrose outer anchorage; ET pilot on board 16 Dec PM (TBC)"),
    ("HIGH CHALLENGE", "Barcelona"): dict(berthed="2026-12-14T03:24", etc="2026-12-15T15:36", ets="2026-12-16T12:00", ets_est=True, source="Master, 15 Dec 20:44Z and 20:38Z; master's in-port report, 15 Dec 15:32Z; agent Alfaship and master's SOF, 15 Dec 15:05Z and 14:57Z; master, 15 Dec 11:08Z; master's SOF update, 15 Dec 07:34Z and 14 Dec 11:33Z; agent Alfaship, 15 Dec 08:10Z; agent Alfaship (Barcelona), 14 Dec 11:22Z",
        note="Master: arrived Barcelona 14 Dec 00:24 LT (13 Dec 23:24 UTC), NOR tendered; agent acknowledged. Earlier ETA 14 Dec 02:00 LT, wsnp (agent and master; before that 13 Dec 21:00–22:00); pilot on board 02:00, first line 02:48, all fast pier 26A 03:24 LT, NOR re-tendered (master's port update, 14 Dec); berths on arrival at pier 26A (Álvarez de la Campa); "
             "discharge commenced 14 Dec 08:12 LT (master and agent). Agent (14 Dec 08:21Z): ETC/ETD 15 Dec PM TBC, subject to discharge rate, bunkers and residue disposal; agent (06:18Z): ETS 15 Dec PM or 16 Dec early AM. Master (14 Dec 11:33Z): discharge briefly suspended 09:06 to 09:18 at shore request; ETC 15 Dec 14:00 LT. Agent (14 Dec 11:22Z): ETC 15 Dec about 14:00, ETD 16 Dec EAM (shown 04:00, est.), subject to bunker supply and residue disposal (list had ETS 14 LPM). Bunkers: suppliers now say on completion of discharge, not on berthing (agent, 13 Dec 16:13Z), which may lengthen the stay. Master and agent (15 Dec, figures at 08:00 LT): most of the cargo discharged; ETC now 15 Dec 15:30 LT (was 14:00); ETD 16 Dec EAM unchanged (agent, 14 Dec 21:32Z). Master (15 Dec 11:08Z): ETC now 15 Dec 16:00 LT; bunker barge and slop trucks attend after the cargo arms are disconnected, sludge barge after bunkering (agent, 15 Dec 09:39Z). SOF (agent 15:05Z, master 14:57Z): NOR accepted 14/0336LT; discharge completed 15/1536LT; ETD 16 Dec EAM after bunkering and residue disposal (agent). Next voyage (Novum to master, 15 Dec 13:42Z, AGW): load Barcelona on/around 18–20 Dec, ETS Barcelona 20 Dec, ETA Skikda 21 Dec, ETS Skikda 23–24 Dec, redelivery to owners on dropping last outward sea pilot Skikda. Master\'s in-port report (15 Dec 15:32Z): ETD 16 Dec 02:00 LT. Bunker barge alongside 15 Dec 17:00 (15 Dec 16:24Z). The next-voyage loading at Barcelona (18–20 Dec) comes after this departure; where she waits in between is not stated. Master (15 Dec 20:44Z): cargo arm off 15/1800LT; bunker barge alongside; she stays at the berth until residue disposal is done: slop trucks 16/0600LT, sludge barge after bunkering or 16/0800LT; no ETD given (shown 16 Dec 12:00, est.). Voyage orders 26DPP174 (15 Dec 21:03Z): load at another Barcelona terminal, then proceed to Skikda for orders. Agent (15 Dec 21:36Z): ETD 16 Dec AM–Noon after residue disposal (consistent with 12:00 shown); load berthing time awaited from the master"),
}
INTERNAL_FILE = "novum-fleet-tracker-internal.html"   # gitignored: holds commercial cargo data


def vessel_key(name):   # "MONARCA I" and "Monarca 1" are the same ship
    k = B.norm(name)
    return re.sub(r"I$", "1", k) if re.search(r"[A-Z]I$", k) and not k.endswith("II") else k


def apply_agent_updates(vessel, stops):
    """Take ETB/ETS from the agents; where a later ETB pushes past the listed ETS, keep the listed time alongside
    (at least 12 h) and move the sailing and the following calls back by the same amount (marked as estimated)."""
    t, iso = B.t, B.iso
    for i, s in enumerate(stops):
        u = next((u for (vn, port), u in AGENT_UPDATES.items() if vessel_key(vn) == vessel_key(vessel) and port == s["port"]), None)
        if not u:
            continue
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
def build():
    as_of, voyages = read_imos(SRC)
    base = read_base()
    base_by = {B.norm(v["name"]): v for v in base["vessels"]}
    # newest Signal export for the fleet (data/signal_positions_*.xlsx), merged over the track in base.html
    sig_files = sorted((HERE / "data").glob("signal_positions_*.xlsx"))
    sig_new = read_signal(sig_files[-1]) if sig_files else {}
    sig_name = sig_files[-1].name if sig_files else base.get("signal_file")
    if sig_files:
        print(f"Signal export {sig_name}: {', '.join(f'{k} {len(v)}d' for k, v in sig_new.items())}")
    wb_by, wb_charter = {}, {}
    if B.XLSX.exists():   # data/positions.xlsx: particulars, open position, remarks, charter dates
        wb_date, wb_vessels, _sire, wb_charter = B.read_workbook()
        wb_by = {v["key"]: v for v in wb_vessels}
        print(f"Position list {B.XLSX.name}: {wb_date}; {len(wb_vessels)} vessels")
    print(f"IMOS report as of {as_of}; {len(voyages)} voyages. Previous build: {base['source']} ({base['report_date']})")
    out, notes = [], []
    for name in VESSELS:
        vs = sorted([v for v in voyages if v["vessel"] == name], key=lambda v: v["calls"][0]["arr"])
        if not vs:
            print(f"  ! {name}: not in the IMOS report"); continue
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
            if c["arr"] is None and a["dep"]:
                c["arr"], c["est_arr"] = B.iso(B.t(a["dep"]) + dt.timedelta(hours=d / kn)), True
                if c["dep"] is None and stay:
                    c["dep"], c["est_dep"] = B.iso(B.t(c["arr"]) + dt.timedelta(hours=stay)), True
                if c["dep"] and B.t(c["dep"]) < B.t(c["arr"]) + dt.timedelta(hours=2):   # keep 2 h in port
                    c["dep"], c["est_dep"] = B.iso(B.t(c["arr"]) + dt.timedelta(hours=2)), True
            legs.append(dict(path=p, nm=round(d)))
        origin = None
        if sched["origin"] and stops and sched["origin"] != stops[0]["port"]:
            p = B.route(sched["origin"], stops[0]["port"]); d = B.path_nm(p)
            origin = dict(port=sched["origin"], name=B.PORTS[sched["origin"]][0], dep=sched["origin_dep"],
                          est=False, path=p, nm=round(d))
        vessels.append(dict(v, stops=stops, legs=legs, origin=origin, region=None, window=None,
                            noon=next((n for k, n in NOON_REPORTS.items() if vessel_key(k) == vessel_key(v["name"])), None),
                            cargo=[o for o in ops if vessel_key(o["vessel"]) == vessel_key(v["name"])]))

    sig_added = read_signal(SIGNAL_ADDED)
    for x in EXTRA:
        track = sig_added.get(B.norm(x["name"]), [])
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
            current = x.get("current") or f"Signal AIS {last['day']}: {last['move'].lower()} near {last['lat']:.2f}, {last['lon']:.2f}" if last else ""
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
    if EXTRA:
        notes.append(dict(vessel="BOM DIA", text="Bom Dia: not in the IMOS report or the position list. From the 10 Dec "
                          "operations update: NOR Punta Cardón 05 Dec (AGW, TBC), ETB 10 Dec PM, loading from 10 Dec LPM, then "
                          "discharge at Texas City; discharge orders of 15 Dec changed this to St. Charles, LA (window 20–22 Dec). No ETS or Texas City ETA given: the map assumes about 2½ days' loading "
                          "(sailing about 13 Dec 06:00) and 12 kn to Texas City; both are estimates."))
        notes.append(dict(vessel="MONTE TAMARO", text="Monte Tamaro: not in the IMOS report or the position list. From the 10 Dec "
                          "operations update: arrived Punta Cardón 03 Dec 21:00, all fast 06 Dec AM, loaded 06–08 Dec, sailed "
                          "10 Dec 01:30 LT; ETA Texas City 16 Dec (no time given, shown at noon). About 1,800 nm in 6½ days, roughly "
                          "12 kn."))
    notes[0:0] = [dict(vessel=v, text=t) for v, t in POSLIST_NOTES]
    notes.insert(0, dict(vessel="", text=f"Itineraries from the Novum position list of {POSLIST_DATE}, with the IMOS Vessel Position "
                                         f"Report of {as_of:%d %b %Y %H:%M} for times the list doesn't give. Particulars, open "
                                         "positions, remarks and charter dates from the position list; Signal AIS track from "
                                         f"{sig_name}."))
    report_date = max(as_of.date(), dt.datetime.strptime(POSLIST_DATE, "%d %b %Y").date() if POSLIST else as_of.date())
    data = dict(report_date=report_date.isoformat(), speed_kn=B.SPEED_KN, source=SRC.name, notes=notes,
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
    qty = re.compile(r"(?:approx\.?\s*)?\b\d[\d,.]*\s*(?:MTS?|KB|KBBLS?|BBLS?|M3|CBM|TONS?)\b(?:\s+(?:of\s+)?[A-Z]{2,6}\b)?", re.I)
    unqty = lambda x: re.sub(r"\s{2,}", " ", qty.sub("", x)) if isinstance(x, str) else x   # quantities stay off the public page
    public = dict(data, ops=[], ops_source=None,
                  vessels=[dict(v, cargo=[], remarks=unqty(v.get("remarks")), current=unqty(v.get("current"))) for v in data["vessels"]])
    write("fleet_map.html", public)
    write("index.html", public)


if __name__ == "__main__":
    build()
