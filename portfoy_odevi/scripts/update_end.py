"""Fetches the ending prices: python3 update_end.py 2026-12-28 [--final]
Gold, silver and USD/TRY: beginning price x change of the Yahoo price, so the source difference
on 14.12 does not look like a gain or a loss. T-bill: PV at the 40.65% purchase yield."""
import json, sys, datetime as dt, subprocess, zoneinfo, pathlib
HERE = pathlib.Path(__file__).resolve().parent.parent
END = dt.date.fromisoformat(sys.argv[1]); BEG = dt.date(2026, 12, 14)
def closes(sym):
    p1 = int(dt.datetime(2026, 12, 11).timestamp()); p2 = int(dt.datetime.combine(END, dt.time()).timestamp()) + 2 * 86400
    u = f"https://query1.finance.yahoo.com/v8/finance/chart/{sym}?period1={p1}&period2={p2}&interval=1d"
    r = json.loads(subprocess.run(["curl", "-s", "-H", "User-Agent: Mozilla/5.0", u], capture_output=True, text=True).stdout)["chart"]["result"][0]
    tz = zoneinfo.ZoneInfo(r["meta"]["exchangeTimezoneName"])
    return {dt.datetime.fromtimestamp(t, tz).date(): c for t, c in zip(r["timestamp"], r["indicators"]["quote"][0]["close"]) if c}
out = {"date": END.isoformat(), "final": "--final" in sys.argv, "price": {}, "yahoo": {}}
for t, s in dict(ASELS="ASELS.IS", TUPRS="TUPRS.IS", YKBNK="YKBNK.IS", AKBNK="AKBNK.IS", BIMAS="BIMAS.IS", NVDA="NVDA", SPCX="SPCX", INTC="INTC").items():
    c = closes(s); assert END in c, f"{t}: no close on {END}, last {max(c)}"
    out["price"][t] = round(c[END], 2)
fx, au, ag = closes("TRY=X"), closes("GCG27.CMX"), closes("SIH27.CMX")   # same futures contract on both dates
for n, s in (("fx", fx), ("gold", au), ("silver", ag)):
    assert BEG in s and END in s, (n, sorted(s)); out["yahoo"][n] = [s[BEG], s[END]]
k = fx[END] / fx[BEG]
out["fx"] = round(51.2330 * k, 4)
out["price"]["GOLD"] = round(6058 * au[END] / au[BEG] * k, 2)
out["price"]["SILVER"] = round(70.86 * ag[END] / ag[BEG] * k, 2)
json.dump(out, open(HERE / "data/end_prices.json", "w"), indent=1); print(json.dumps(out, indent=1))
