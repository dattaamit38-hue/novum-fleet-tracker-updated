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
         # 30 Nov (Novum): en route to Punta Cardon, ETA 05/1200LT. Last Signal position 29 Nov, Delaware River.
         status="At sea", current="En route to Punta Cardón, ETA 05 Dec 12:00 LT (Novum, 30 Nov)",
         stops=[dict(port="Delaware", arr=None, dep=None, act="Port call", voy="Signal voy 125", tbc=True,
                     note="Signal AIS 29 Nov: stopped in the Delaware River; departure time not reported"),
                dict(port="PuntaCardon", arr="2026-12-05T12:00", dep=None, act="Discharge", voy="Signal voy 125", tbc=False,
                     note="En route to Punta Cardon, ETA 05/1200LT (Novum, 30 Nov); to discharge")]),
    dict(name="MONTE TAMARO", imo="9393096", mmsi="636026194", flag="Liberia", year=2009, dwt=75.0, loa=229, beam=33,
         type="Panamax (LR1) tanker",
         # 01 Dec (Novum): at Jose Terminal waiting to discharge; ETS Jose 02/1600LT; ETA Punta Cardon 03/1800LT.
         # Last Signal day 20 Nov (Houston).
         status="In port (waiting to discharge)",
         current="At Jose Terminal, waiting to discharge; ETS 02 Dec 16:00 LT; ETA Punta Cardón 03 Dec 18:00 LT (Novum, 01 Dec)",
         stops=[dict(port="Jose", arr=None, dep="2026-12-02T16:00", act="Discharge", voy="", tbc=False, alongside=True,
                     note="At Jose Terminal waiting to discharge; ETS 02/1600LT (Novum, 01 Dec)"),
                dict(port="PuntaCardon", arr="2026-12-03T18:00", dep=None, act="Port call", voy="", tbc=False,
                     note="ETA Punta Cardon 03/1800LT (Novum, 01 Dec)")]),
]

# ----------------------------------------------------------------------------- ports and routes IMOS adds
B.PORTS.update({
    "Delaware":    ("Delaware River (Marcus Hook), US", 39.81, -75.40),
    "PuntaCardon": ("Punta Cardón, VE", 11.62, -70.22),
    "Jose":        ("Jose Terminal, VE", 10.11, -64.85),
    "TTSTSN":      ("STS north of Trinidad", 11.26, -61.53),
    "Galveston":   ("Galveston, TX", 29.31, -94.79),
    "Antigua":     ("St. John's, Antigua", 17.125, -61.86),
    "SanJuan":     ("San Juan, PR", 18.47, -66.11),
    "StEustatius": ("St. Eustatius", 17.48, -62.98),
    "Cristobal":   ("Cristóbal (Panama Canal), PA", 9.36, -79.91),
    "Balboa":      ("Balboa (Panama Canal), PA", 8.95, -79.57),
    "Kingston": ("Kingston, JM", 17.95, -76.82),
    "StJames":  ("St. James, LA", 30.03, -90.85),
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
    ("Georgetown", "StCroix"): GEO_STX,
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
    ("Georgetown", "Antigua"): [(6.81, -58.16), (6.85, -58.17), (7.2, -58.2), (8.5, -58.6), (10.5, -59.5),
                                (14.5, -60.6), (15.5, -60.6), (16.5, -60.8), (16.88, -61.6), (16.95, -61.95),
                                (17.125, -61.86)],
    ("PortArthur", "Manaus"): B.join(B.ROUTES[("PortArthur", "BarraNorte")], B.rev(B.AMAZON)),
    ("SanJuan", "StEustatius"): [(18.47, -66.11), (18.6, -66.0), (18.65, -65.3), (18.95, -64.6), (18.85, -64.0),
                                 (17.75, -63.6), (17.4, -63.15), (17.48, -62.98)],
    ("Guayanilla", "StEustatius"): [(17.98, -66.77), (17.85, -65.6), (18.0, -64.9), (17.95, -64.0), (17.45, -63.2),
                                    (17.48, -62.98)],
    ("StEustatius", "Cristobal"): [(17.48, -62.98), (17.0, -63.5), (15.0, -68.0), (13.0, -74.0), (11.0, -78.0),
                                   (9.6, -79.85), (9.36, -79.91)],
    ("Cristobal", "Balboa"): [(9.36, -79.91), (9.27, -79.92), (9.12, -79.73), (9.0, -79.6), (8.95, -79.57)],
    # Jose -> along the Venezuelan coast, south of Bonaire and Curacao, round Cabo San Roman -> Punta Cardon
    ("Jose", "PuntaCardon"): [(10.11, -64.85), (10.4, -64.95), (10.6, -65.6), (10.9, -66.6), (11.0, -67.5),
                              (11.3, -68.3), (11.75, -68.9), (12.0, -69.4), (12.35, -69.9), (12.3, -70.25),
                              (11.9, -70.35), (11.62, -70.22)],
})


# ----------------------------------------------------------------------------- position list itineraries
# Novum position list (data/positions.xlsx, "Remarks" column). Where a vessel is listed here, these calls replace
# the IMOS ones ahead of the report; the IMOS origin (last port sailed) is kept. Times are local time as written:
# AM=08:00, PM=16:00, LPM=18:00, EAM=04:00, Noon=12:00. "(IMOS)" marks a time the list doesn't give, taken from IMOS.
# arr/dep None: worked out at 12 kn from the next/previous call.
POSLIST_DATE = "09 Dec 2026"
POSLIST = {
    "ASOPOS": [
        dict(port="Guayanilla", arr="2026-12-05T18:00", dep="2026-12-08T08:00", act="Discharge",
             voy="26DPP141", tbc=False, note="Discharged full cargo at CORCO; ETS Guayanilla 08 AM (07 Dec list)"),
        dict(port="NYH", arr="2026-12-13T20:00", dep="2026-12-16T16:00", act="Load", voy="26DPP165", tbc=True,
             note="Jones Act waiver obtained; ETA NYH 13/2000LT (expecting heavy weather); ETS 16 PM"),
        dict(port="Guayanilla", arr="2026-12-22T04:00", dep="2026-12-24T08:00", act="Discharge", voy="26DPP165", tbc=True,
             note="ETA Guayanilla 22 EAM; ETS 24 AM"),
        dict(port="SanJuan", arr="2026-12-24T16:00", dep="2026-12-25T12:00", act="Discharge", voy="26DPP165", tbc=True,
             note="ETA San Juan 24 PM; open San Juan 25 Dec (TBC)")],
    "VALLE BIANCA": [
        dict(port="BarraNorte", arr="2026-12-05T04:32", dep="2026-12-05T10:32", act="Transit", voy="26DPP132", tbc=False,
             note="Amazon bar outbound (IMOS time)"),
        dict(port="Guayanilla", arr="2026-12-10T11:00", etb="2026-12-11T08:00", dep="2026-12-12T18:00", act="Discharge",
             voy="26DPP132", tbc=False, note="ETA Guayanilla 10/1100LT; ETB 11 AM; ETS 12/1800LT"),
        dict(port="SanJuan", arr=None, dep="2026-12-14T16:00", act="Discharge", voy="26DPP132", tbc=False,
             note="ETA San Juan given as 12/LPM, the same time as the Guayanilla ETS, so the arrival is worked out "
                  "at 12 kn; ETS 14 PM"),
        dict(port="StEustatius", arr="2026-12-15T08:00", dep="2026-12-16T16:00", act="Port call", voy="26DPP132", tbc=True,
             note="Next voyage: ETA St. Eustatius 15 AM (TBC); ETS 16 PM"),
        dict(port="Cristobal", arr="2026-12-20T08:00", dep=None, act="Transit", voy="26DPP132", tbc=True,
             note="ETA Cristobal 20 AM; Panama Canal transit (2 days' waiting allowed)"),
        dict(port="Balboa", arr="2026-12-22T16:00", dep="2026-12-24T12:00", act="Port call", voy="26DPP132", tbc=True,
             note="ETA Balboa 22 PM (TBC, allowing 2 days' waiting); open Balboa 24 Dec (TBC)")],
    "VALVERDE": [
        dict(port="Dongying", arr="2026-12-27T15:00", dep="2026-12-29T15:00", act="Discharge", voy="26DPP142", tbc=True,
             note="ETA 27 Dec 1500LT; open 29 Dec (TBC)")],
    "XANTHOS": [
        dict(port="Manaus", arr="2026-12-04T13:00", dep=None, act="Discharge", voy="26DPP129", tbc=False,
             note="Discharge and tank preparation completed; now transiting to Itacoatiara"),
        dict(port="Itacoatiara", arr="2026-12-09T16:00", dep="2026-12-17T16:00", act="Load", voy="26DPP150", tbc=False,
             note="Backload Bretana; ETA Ita 09 PM; ETS 17 PM"),
        dict(port="BarraNorte", arr="2026-12-19T08:00", dep="2026-12-19T08:00", act="Transit", voy="26DPP150", tbc=False,
             note="Tidal window at Barra Norte 19 AM (earliest crossing)"),
        dict(port="Guayanilla", arr="2026-12-27T04:00", dep="2026-12-29T08:00", act="Discharge", voy="26DPP150", tbc=True,
             note="Tidal-window ETA Guayanilla 27 EAM (TBC); ETS 29 AM"),
        dict(port="SanJuan", arr="2026-12-29T16:00", dep="2026-12-31T12:00", act="Discharge", voy="26DPP150", tbc=True,
             note="Given as 'ETS San Juan 29/PM', read as ETA San Juan 29 PM; open 31 Dec (TBC)")],
    "VICTORY": [
        dict(port="StJames", arr="2026-11-29T19:00", dep="2026-12-06T09:54", act="Load", voy="26DPP157", tbc=False,
             note="Loaded; departed St. James 06/0954LT"),
        dict(port="Palenque", arr="2026-12-11T19:00", dep="2026-12-15T16:00", act="Discharge", voy="26DPP157", tbc=False,
             note="ETA Palenque 11/1900LT; ETS 15 PM"),
        dict(port="Galveston", arr="2026-12-20T16:00", dep="2026-12-22T16:00", act="Load", voy="26DPP172", tbc=True,
             note="Next voyage: ETA Galveston 20 PM; ETS 22 PM"),
        dict(port="BarraNorte", arr="2027-01-03T18:00", dep=None, act="Transit", voy="26DPP172", tbc=True,
             note="ETA Barra Norte 03 Jan LPM"),
        dict(port="Manaus", arr="2027-01-06T16:00", dep=None, act="Discharge", voy="26DPP172", tbc=True,
             note="ETA Manaus 06 Jan PM")],
    "HIGH CHALLENGE": [
        dict(port="Valencia", arr="2026-12-09T16:00", etb="2026-12-10T08:00", dep="2026-12-11T12:00", act="Discharge",
             voy="26DPP151", tbc=False, note="Arrived Valencia 09/1600LT, at anchorage; ETB 10 AM; ETS 11/1200LT (TBC)"),
        dict(port="Barcelona", arr="2026-12-12T04:00", dep="2026-12-13T08:00", act="Discharge", voy="26DPP151", tbc=True,
             note="ETA 12/0400LT (TBC); ETS 13 AM (TBC). Next voyage: load Barcelona, discharge Skikda (TBC); "
                  "redelivery to owners on/around 23–24 Dec")],
    "ATA VOYAGER": [
        dict(port="Georgetown", arr="2026-12-06T20:00", dep="2026-12-09T08:00", act="Discharge", voy="26DPP158", tbc=False,
             note="Discharged at Georgetown; ETS 09 AM (07 Dec list)"),
        dict(port="StCroix", arr="2026-12-12T20:00", dep="2026-12-14T20:00", act="Load", voy="Next voyage", tbc=True,
             note="ETA St. Croix 12/2000LT; ETS 14/2000LT"),
        dict(port="Georgetown", arr="2026-12-18T02:00", dep="2026-12-21T12:00", act="Discharge", voy="Next voyage", tbc=True,
             note="ETA Georgetown 18/0200LT; open 21 Dec (TBC)")],
    "MONARCA 1": [
        dict(port="Georgetown", arr="2026-12-07T12:00", etb="2026-12-10T14:30", dep="2026-12-13T08:00", act="Discharge",
             voy="26DPP143", tbc=False, note="At anchor Georgetown; ETB Vreed en Hoop 10/1430LT; ETS 13 AM"),
        dict(port="Antigua", arr="2026-12-16T08:00", dep=None, act="Port call", voy="Next voyage", tbc=True,
             note="Next voyage: ETA Antigua 16 AM (TBC)")],
}
POSLIST_STATUS = {   # where the list's remarks say more than the times do
    "ASOPOS": "At sea, to New York Harbor",
    "VALLE BIANCA": "At sea",
    "XANTHOS": "At sea, Manaus to Itacoatiara",
    "VICTORY": "At sea",
    "HIGH CHALLENGE": "At Valencia anchorage",
    "ATA VOYAGER": "At sea, to St. Croix",
    "MONARCA 1": "At anchor, Georgetown",
}
POSLIST_NOTES = [
    ("ASOPOS", "Asopos: sailed Guayanilla 08 Dec. Next voyage 26DPP165: ETA NYH 13 Dec 20:00 (heavy weather expected), ETS 16 Dec PM; Guayanilla 22 EAM to 24 AM; San Juan 24 PM; open 25 Dec (TBC, shown at noon)."),
    ("VALLE BIANCA", "Valle Bianca: ETA Guayanilla 10 Dec 11:00, ETB 11 AM, ETS 12/1800LT. The list gives ETA San Juan 12/LPM, the same time as the Guayanilla ETS, so the map works the arrival out at 12 kn (about midnight). ETS San Juan 14 PM; St. Eustatius 15–16 Dec (TBC); Cristobal 20 AM; Balboa 22 PM (TBC, 2 days' waiting); open 24 Dec."),
    ("VICTORY", "Victory: ETA Palenque 11 Dec 19:00, ETS 15 PM. Next voyage 26DPP172: Galveston 20–22 Dec, Barra Norte 03 Jan LPM, Manaus 06 Jan PM. The list's open column still says Palenque 13 Dec PM."),
    ("HIGH CHALLENGE", "High Challenge: arrived Valencia 09 Dec 16:00, at anchorage; ETB 10 AM; ETS 11/1200LT (TBC); Barcelona 12/0400LT to 13 AM (TBC). Redelivery to owners now on/around 23–24 Dec."),
    ("XANTHOS", "Xanthos: discharge and tank preparation done at Manaus; transiting to Itacoatiara (ETA 09 PM; the Manaus departure is worked out from it). ETS Ita 17 PM; Barra Norte 19 AM; Guayanilla 27 EAM to 29 AM; then San Juan, given as 'ETS San Juan 29/PM' and read as the ETA. Open 31 Dec (TBC)."),
    ("ATA VOYAGER", "Ata Voyager: at sea from Georgetown (sailed 09 Dec AM per the 07 Dec list) to St. Croix, ETA 12/2000LT, ETS 14/2000LT; back to Georgetown ETA 18/0200LT; open 21 Dec (TBC)."),
    ("MONARCA 1", "Monarca 1: at anchor off Georgetown; ETB Vreed en Hoop 10/1430LT; ETS 13 AM; next voyage ETA Antigua 16 AM (TBC)."),
]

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
            if a["dep"] is None and c["arr"]:
                a["dep"], a["est_dep"] = B.iso(B.t(c["arr"]) - dt.timedelta(hours=d / B.SPEED_KN)), True
            if c["arr"] is None and a["dep"]:
                c["arr"], c["est_arr"] = B.iso(B.t(a["dep"]) + dt.timedelta(hours=d / B.SPEED_KN)), True
                if c["dep"] and B.t(c["dep"]) < B.t(c["arr"]) + dt.timedelta(hours=2):   # keep 2 h in port
                    c["dep"], c["est_dep"] = B.iso(B.t(c["arr"]) + dt.timedelta(hours=2)), True
            legs.append(dict(path=p, nm=round(d)))
        origin = None
        if sched["origin"] and stops and sched["origin"] != stops[0]["port"]:
            p = B.route(sched["origin"], stops[0]["port"]); d = B.path_nm(p)
            origin = dict(port=sched["origin"], name=B.PORTS[sched["origin"]][0], dep=sched["origin_dep"],
                          est=False, path=p, nm=round(d))
        vessels.append(dict(v, stops=stops, legs=legs, origin=origin, region=None, window=None))

    sig_added = read_signal(SIGNAL_ADDED)
    for x in EXTRA:
        track = sig_added.get(B.norm(x["name"]), [])
        last = track[-1] if track else None
        stops = [dict(s) for s in x.get("stops", [])]
        for st in stops:
            st["name"], st["lat"], st["lon"] = B.PORTS[st["port"]]
            st["est_dep"] = st["est_arr"] = False
        legs = []
        for i in range(len(stops) - 1):
            a, c = stops[i], stops[i + 1]
            p = B.route(a["port"], c["port"]); d = B.path_nm(p)
            kn = c.pop("speed", None) or B.SPEED_KN
            if a["dep"] is None and c["arr"]:
                a["dep"], a["est_dep"] = B.iso(B.t(c["arr"]) - dt.timedelta(hours=d / kn)), True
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
                            window=None))
        print(f"  {x['name']}: {len(track)} Signal days (last {last['day'] if last else '-'}); {len(stops)} stops")
    if EXTRA:
        notes.append(dict(vessel="BOM DIA", text="Bom Dia: not in the IMOS report. En route to Punta Cardon, ETA 05 Dec 12:00 LT "
                          "(Novum, 30 Nov). Last Signal position 29 Nov in the Delaware River; the departure time is not reported, "
                          "so it is worked out from the ETA at 12 kn."))
        notes.append(dict(vessel="MONTE TAMARO", text="Monte Tamaro: not in the IMOS report. At Jose Terminal waiting to discharge; "
                          "ETS Jose 02 Dec 16:00 LT, ETA Punta Cardon 03 Dec 18:00 LT (Novum, 01 Dec). That is about 400 nm in 26 h, "
                          "roughly 15.5 kn. The Signal track (to 20 Nov, Houston) is shown for history."))
    notes[0:0] = [dict(vessel=v, text=t) for v, t in POSLIST_NOTES]
    notes.insert(0, dict(vessel="", text=f"Itineraries from the Novum position list of {POSLIST_DATE}, with the IMOS Vessel Position "
                                         f"Report of {as_of:%d %b %Y %H:%M} for times the list doesn't give. Particulars, open "
                                         "positions, remarks and charter dates from the position list; Signal AIS track from "
                                         f"{sig_name}."))
    report_date = max(as_of.date(), dt.datetime.strptime(POSLIST_DATE, "%d %b %Y").date() if POSLIST else as_of.date())
    data = dict(report_date=report_date.isoformat(), speed_kn=B.SPEED_KN, source=SRC.name, notes=notes,
                signal_file=sig_name, generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M"), vessels=vessels)
    html = (HERE / "template.html").read_text()
    html = html.replace("/*__DATA__*/null", json.dumps(data, separators=(",", ":"), default=str))
    (HERE / "fleet_map.html").write_text(html)
    print(f"Wrote {HERE / 'fleet_map.html'} ({len(html) // 1024} KB)")


if __name__ == "__main__":
    build()
