"""Eurostat Comext (DS-045409: EU trade since 1988 by HS2-4-6 and CN8) client.

No API key needed. Example:
    python3 comext.py --partner TR --product 39076100 --years 2016-2025

Comext reports trade from the EU side: flow 1 = EU imports (i.e. partner's
exports to the EU), flow 2 = EU exports to partner.
"""
import argparse
import itertools
import json
import sys
import urllib.parse
import urllib.request

BASE = "https://ec.europa.eu/eurostat/api/comext/dissemination/statistics/1.0/data/"


def fetch(dataset="DS-045409", **filters):
    """Query Comext and return a list of dicts, one per non-empty cell.

    Each filter value may be a string or a list of strings.
    """
    params = [("format", "JSON")]
    for key, val in filters.items():
        for v in val if isinstance(val, (list, tuple)) else [val]:
            params.append((key, str(v)))
    url = BASE + dataset + "?" + urllib.parse.urlencode(params)
    with urllib.request.urlopen(url, timeout=120) as resp:
        data = json.load(resp)
    if "error" in data:
        raise RuntimeError(data["error"])

    dims = data["id"]
    sizes = data["size"]
    codes = []
    for d in dims:
        idx = data["dimension"][d]["category"]["index"]
        codes.append(sorted(idx, key=idx.get))
    values = data["value"]
    rows = []
    for flat, combo in enumerate(itertools.product(*[range(s) for s in sizes])):
        v = values.get(str(flat))
        if v is None:
            continue
        row = {d: codes[i][combo[i]] for i, d in enumerate(dims)}
        row["value"] = v
        rows.append(row)
    return rows


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--reporter", default="EU27_2020")
    ap.add_argument("--partner", default="TR")
    ap.add_argument("--product", required=True, help="CN8 or HS2/4/6 code")
    ap.add_argument("--flow", default="1", help="1=EU import, 2=EU export")
    ap.add_argument("--years", default="2016-2025", help="e.g. 2016-2025 or 2024")
    args = ap.parse_args()

    if "-" in args.years:
        a, b = map(int, args.years.split("-"))
        years = [str(y) for y in range(a, b + 1)]
    else:
        years = [args.years]

    rows = fetch(freq="A", reporter=args.reporter, partner=args.partner,
                 product=args.product, flow=args.flow, time=years,
                 indicators=["VALUE_IN_EUROS", "QUANTITY_IN_100KG"])
    table = {}
    for r in rows:
        table.setdefault(r["time"], {})[r["indicators"]] = r["value"]

    out = sys.stdout
    out.write("year\tvalue_eur\tquantity_tonnes\n")
    for y in years:
        t = table.get(y, {})
        val = t.get("VALUE_IN_EUROS")
        qty = t.get("QUANTITY_IN_100KG")
        out.write(f"{y}\t{'' if val is None else round(val)}\t{'' if qty is None else round(qty / 10, 1)}\n")


if __name__ == "__main__":
    main()
