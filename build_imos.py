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
import json, re, sys, datetime as dt
from pathlib import Path
from bs4 import BeautifulSoup

import build as B

HERE = Path(__file__).parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "data" / "IMOS_Vessel_Position_Report.xls"
BASE_HTML = HERE / "base.html"    # last build of the original tracker: particulars, SIRE, charter and Signal AIS

VESSELS = ["ASOPOS", "VALLE BIANCA", "VALVERDE", "XANTHOS", "VICTORY", "HIGH CHALLENGE", "ATA VOYAGER", "MONARCA 1"]

# Ships not in the IMOS report: shown with live AIS only (no schedule). Particulars from public ship registers
# (Maritime Optima / MagicPort, Nov 2026); DWT in thousands of MT, LOA and beam in metres.
EXTRA = [
    dict(name="BOM DIA", imo="9390173", mmsi="636014423", flag="Liberia", year=2009, dwt=110.0, loa=248, beam=44,
         type="Aframax tanker"),
    dict(name="MONTE TAMARO", imo="9393096", mmsi="636026194", flag="Liberia", year=2009, dwt=76.6, loa=229, beam=33,
         type="Panamax (LR1) tanker"),
]

# ----------------------------------------------------------------------------- ports and routes IMOS adds
B.PORTS.update({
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
    ("PortOfSpain", "Georgetown"): B.rev(GEO_POS2),
    ("Georgetown", "PortOfSpain"): GEO_POS2,
    ("Georgetown", "StCroix"): GEO_STX,
    ("Itacoatiara", "BarraNorte"): B.AMAZON_ITA,
    ("BarraNorte", "Guayanilla"): B.join(B.GUIANA, B.GATE, B.CARIB_TO_GUAY),
    ("PortArthur", "StJames"): B.join(PA_SWP, MISS_SJ),
    ("StJames", "Palenque"): B.join(B.rev(MISS_SJ), B.SWP_TO_PAL),
    ("Kingston", "PortArthur"): B.join(KIN_YUC, B.rev(B.GULF_PA)),
})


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
        # what changed against the previous position list
        old_open = parse_old_open(b.get("open_date"), end["dep"].year if end["dep"] else as_of.year)
        if old_open and end["dep"] and abs((end["dep"].date() - old_open.date()).days) >= 1:
            notes.append(dict(vessel=name, text=f"{name.title()}: IMOS opens {end['dep']:%d %b} at {B.PORTS[end['key']][0]}; "
                                                f"the previous position list said {b.get('open_date')} at {b.get('open_pos')}."))
        print(f"  {name}: {status}; {len(stops)} calls ahead; open {open_pos} {open_date}")

        v = dict(name=b["name"], segment=b.get("segment"), year=b.get("year"), dwt=b.get("dwt"), cubics=b.get("cubics"),
                 draft=b.get("draft"), beam=b.get("beam"), loa=b.get("loa"), cargoes=b.get("cargoes"),
                 open_pos=open_pos, open_date=open_date, current=current, remarks=remarks,
                 status=status, signal=b.get("signal", []), charter=b.get("charter"),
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
        legs = []
        for i in range(len(stops) - 1):
            a, c = stops[i], stops[i + 1]
            p = B.route(a["port"], c["port"]); d = B.path_nm(p)
            if a["dep"] is None and c["arr"]:
                a["dep"], a["est_dep"] = B.iso(B.t(c["arr"]) - dt.timedelta(hours=d / B.SPEED_KN)), True
            if c["arr"] is None and a["dep"]:
                c["arr"], c["est_arr"] = B.iso(B.t(a["dep"]) + dt.timedelta(hours=d / B.SPEED_KN)), True
            legs.append(dict(path=p, nm=round(d)))
        origin = None
        if sched["origin"] and stops:
            p = B.route(sched["origin"], stops[0]["port"]); d = B.path_nm(p)
            origin = dict(port=sched["origin"], name=B.PORTS[sched["origin"]][0], dep=sched["origin_dep"],
                          est=False, path=p, nm=round(d))
        vessels.append(dict(v, stops=stops, legs=legs, origin=origin, region=None, window=None))

    for x in EXTRA:
        vessels.append(dict(name=x["name"], segment=None, year=x["year"], dwt=x["dwt"], cubics=None, draft=None,
                            beam=x["beam"], loa=x["loa"], cargoes=None, open_pos=None, open_date=None,
                            current=f"{x['type']}, {x['flag']} flag, IMO {x['imo']}. Position from live AIS only.",
                            remarks=f"Not in the IMOS position report; no schedule. IMO {x['imo']}, MMSI {x['mmsi']}.",
                            status="No IMOS schedule", signal=[], charter=None,
                            stops=[], legs=[], origin=None, region=None, window=None))
        print(f"  {x['name']}: added without a schedule (AIS only)")
    if EXTRA:
        notes.append(dict(vessel="", text=", ".join(x["name"].title() for x in EXTRA) + " are not in the IMOS report, so they "
                          "have no schedule; their position comes from live AIS only. Particulars are from public ship registers."))
    notes.insert(0, dict(vessel="", text=f"Schedule from the IMOS Vessel Position Report of {as_of:%d %b %Y %H:%M}. "
                                         "Particulars, SIRE, charter dates and the Signal AIS track are carried over from the "
                                         f"position list of {base['report_date']}."))
    data = dict(report_date=as_of.date().isoformat(), speed_kn=B.SPEED_KN, source=SRC.name, notes=notes,
                signal_file=base.get("signal_file"), generated=dt.datetime.now().strftime("%Y-%m-%d %H:%M"), vessels=vessels)
    html = (HERE / "template.html").read_text()
    html = html.replace("/*__DATA__*/null", json.dumps(data, separators=(",", ":"), default=str))
    (HERE / "fleet_map.html").write_text(html)
    print(f"Wrote {HERE / 'fleet_map.html'} ({len(html) // 1024} KB)")


if __name__ == "__main__":
    build()
