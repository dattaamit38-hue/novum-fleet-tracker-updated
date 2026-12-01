# Novum fleet tracker updated

The Novum fleet map with the schedule taken from the IMOS Vessel Position Report. A second site alongside the
original Novum Fleet Tracker, which is unchanged.

- Open `index.html` in a browser, or use the GitHub Pages link for this repository.
- To update: export the Vessel Position Report from IMOS and save it as `data/IMOS_Vessel_Position_Report.xls`,
  run `python3 build_imos.py`, then copy `fleet_map.html` to `index.html`.
  Needs `pip install beautifulsoup4 lxml openpyxl`.
- Port calls, arrival and departure times (actual or estimated), cargo refs, agents and ROB come from IMOS.
- When a newer Novum position list arrives, save it as `data/positions.xlsx` and update `POSLIST` in `build_imos.py`
  (the list's itineraries are free text, so they are typed in there). Listed vessels then use the list's itinerary,
  with IMOS times where the list gives none; particulars, open positions, remarks and charter dates come from the workbook.
  Particulars, SIRE, charter dates and the Signal AIS track come from `base.html`, a copy of the original
  tracker's `index.html`. Copy a fresh one over it when the original is rebuilt.
- The vessels shown are listed in `VESSELS` in `build_imos.py`.
- Ships not in the IMOS report (Bom Dia, Monte Tamaro) are listed in `EXTRA` in `build_imos.py`. Their track and
  latest position come from their Signal export, saved as `data/signal_added_vessels.xlsx`; next port and ETA come
  from the ship's AIS destination where it reports one. Update `EXTRA` when a new Signal export arrives.
- Live AIS: the page reads the original tracker's feed (`ais-data` branch of novum-fleet-tracker) for its 8 ships,
  and this repository's own feed for the ships in `ais_ships.json`. `.github/workflows/ais.yml` runs `ais_relay.py`
  every 30 minutes and saves `ais.json` to this repository's `ais-data` branch. It needs the repository secret
  `AISSTREAM_API_KEY` (Settings → Secrets and variables → Actions); the same key as the original tracker works.

The IMOS export is not stored in this repository (`data/` is ignored).
