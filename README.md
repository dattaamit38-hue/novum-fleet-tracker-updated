# Novum fleet tracker updated

The Novum fleet map with the schedule taken from the IMOS Vessel Position Report. A second site alongside the
original Novum Fleet Tracker, which is unchanged.

- Open `index.html` in a browser, or use the GitHub Pages link for this repository.
- To update: export the Vessel Position Report from IMOS and save it as `data/IMOS_Vessel_Position_Report.xls`,
  run `python3 build_imos.py`, then copy `fleet_map.html` to `index.html`.
  Needs `pip install beautifulsoup4 lxml openpyxl`.
- Port calls, arrival and departure times (actual or estimated), cargo refs, agents and ROB come from IMOS.
  Particulars, SIRE, charter dates and the Signal AIS track come from `base.html`, a copy of the original
  tracker's `index.html`. Copy a fresh one over it when the original is rebuilt.
- The vessels shown are listed in `VESSELS` in `build_imos.py`.
- Live AIS positions are read from the original tracker's AIS feed (`ais-data` branch of novum-fleet-tracker),
  so this site needs no AIS key or workflow of its own.

The IMOS export is not stored in this repository (`data/` is ignored).
