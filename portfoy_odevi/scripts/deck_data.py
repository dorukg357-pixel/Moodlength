"""Exports the numbers used in the deck from the finished workbook."""
import json, pathlib
from openpyxl import load_workbook
H = pathlib.Path(__file__).resolve().parent.parent
w = load_workbook(H / "Portfolio_Term_Paper.xlsx", data_only=True)
def rows(n, c): return [[(x.isoformat() if hasattr(x, "isoformat") else x) for x in r] for r in w[n].iter_rows(max_col=c, values_only=True)]
d = {"begin": rows("Beginning Portfolio", 11), "risk": rows("Risk Profiles", 14), "beta": rows("Beta", 8), "ratios": rows("Financial Ratios", 9),
     "end": rows("Ending Portfolio", 12), "debt": rows("USD Debt Plan", 5), "wp": rows("Weekly Prices", 11)[-3:], "wphead": rows("Weekly Prices", 11)[1], "ep": json.load(open(H / "data/end_prices.json"))}
json.dump(d, open(H / "data/deck_data.json", "w"), ensure_ascii=False)
