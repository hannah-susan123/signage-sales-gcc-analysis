"""Fetch real GCC indicators from the World Bank Open Data API and save them with source links.
Only values returned by the API are stored; nothing is estimated or filled in."""
import json, datetime, urllib.request, pathlib

COUNTRIES = {"SAU": "Saudi Arabia", "QAT": "Qatar", "OMN": "Oman", "KWT": "Kuwait", "BHR": "Bahrain"}
INDICATORS = {
    "SP.POP.TOTL": "Population",
    "NY.GDP.MKTP.CD": "GDP (current US$)",
    "NY.GDP.PCAP.CD": "GDP per capita (current US$)",
    "NY.GDP.MKTP.KD.ZG": "GDP growth (annual %)",
    "NE.CON.PRVT.CD": "Household consumption (current US$)",   # retail signal
    "NV.IND.TOTL.ZS": "Industry incl. construction (% of GDP)",  # construction signal
    "ST.INT.ARVL": "International tourist arrivals",              # tourism signal
    "SP.URB.TOTL.IN.ZS": "Urban population (% of total)",
}
OUT = pathlib.Path(__file__).resolve().parent.parent / "data" / "gcc_indicators.json"

def main():
    today = datetime.date.today().isoformat()
    rows = []
    for code, name in INDICATORS.items():
        url = (f"https://api.worldbank.org/v2/country/{';'.join(COUNTRIES)}/indicator/{code}"
               f"?format=json&mrnev=1&per_page=50")
        for attempt in range(4):
            try:
                data = json.load(urllib.request.urlopen(url, timeout=60)); break
            except Exception as e:
                print("retry", code, e)
        else:
            print("skipped (could not fetch):", code); continue
        for r in data[1] or []:
            if r["value"] is None:
                continue
            rows.append({"country": COUNTRIES[r["countryiso3code"]], "indicator_code": code,
                         "indicator": name, "year": r["date"], "value": r["value"],
                         "source": "World Bank Open Data",
                         "source_url": f"https://data.worldbank.org/indicator/{code}",
                         "api_url": url, "accessed": today})
    OUT.parent.mkdir(exist_ok=True)
    OUT.write_text(json.dumps(rows, indent=1))
    print(f"saved {len(rows)} values to {OUT}")

if __name__ == "__main__":
    main()
