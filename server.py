"""
World Bank Pink Sheet MCP Connector (SRC-WORLDBANK)
===================================================

A Model Context Protocol server for the World Bank "Pink Sheet" — the monthly
long-run commodity price benchmarks (energy, metals, agriculture). It serves
SRC-WORLDBANK for the Bottleneck framework (M0.5) and CSR: the long-run price
context for the commodities lens where exchange feeds don't reach.

The Pink Sheet is published as a monthly Excel workbook (BULK_FILE). This
connector downloads and parses it (cached), and adds the analytical read the
frameworks use: where does a commodity sit in its multi-year range — is it
breaking out (CSR Gate-1 context) or mid-range?

Tools:
  * commodity_price -> a named commodity's monthly price history + a multi-year
                       range read (latest vs the multi-year high/low, % from each,
                       and a breakout verdict)
  * commodity_index -> a Pink Sheet price index (Energy, Metals & Minerals,
                       Agriculture, ...) over time with a trend read
  * list_series     -> the available commodity names (with units) and index names

Data access (per the blueprint): FREE, BULK_FILE + REST_API, MONTHLY,
PIT_PARTIAL, LIC_OPEN. Key = commodity + month.

The download URL drifts when the WB republishes; override with WORLDBANK_PINK_URL
if the default ever 404s (find it at worldbank.org/en/research/commodity-markets).

Transports: stdio (default) or streamable-http (MCP_TRANSPORT=http -> /mcp).
"""

from __future__ import annotations

import io
import os
import re
import time
from typing import Any

import httpx
from mcp.server.fastmcp import FastMCP
from mcp.server.transport_security import TransportSecuritySettings

try:
    from openpyxl import load_workbook
except Exception:  # pragma: no cover
    load_workbook = None

# ----------------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------------

PINK_URL = os.environ.get(
    "WORLDBANK_PINK_URL",
    "https://thedocs.worldbank.org/en/doc/"
    "5d903e848db1d1b83e0ec8f744e55570-0350012021/related/"
    "CMO-Historical-Data-Monthly.xlsx")
CACHE_TTL = float(os.environ.get("WORLDBANK_CACHE_TTL", "43200"))  # 12h
RANGE_YEARS = float(os.environ.get("WORLDBANK_RANGE_YEARS", "5"))

_security = TransportSecuritySettings(enable_dns_rebinding_protection=False)
mcp = FastMCP("worldbank-pinksheet", transport_security=_security)

_DATE = re.compile(r"^\s*(\d{4})M(\d{2})\s*$")
_CACHE: dict[str, Any] = {"ts": 0.0, "prices": None, "indices": None}


# ----------------------------------------------------------------------------
# Parsing
# ----------------------------------------------------------------------------

def _num(v: Any) -> float | None:
    if v is None:
        return None
    try:
        f = float(str(v).replace(",", "").strip())
        return f
    except (TypeError, ValueError):
        return None


def _parse_sheet(rows: list[tuple]) -> dict | None:
    """Adaptive parse: find the first date-coded row, infer the name/unit rows
    above it, then read the time series. Robust to small layout drift."""
    data_start = None
    for i, row in enumerate(rows):
        c0 = row[0] if row else None
        if isinstance(c0, str) and _DATE.match(c0):
            data_start = i
            break
    if data_start is None:
        return None
    # name row = the row (within 6 above data) with the most text cells
    name_i, best = max(0, data_start - 1), -1
    for i in range(max(0, data_start - 6), data_start):
        cnt = sum(1 for c in rows[i][1:] if isinstance(c, str) and c.strip())
        if cnt > best:
            best, name_i = cnt, i
    names = rows[name_i]
    unit_row = rows[name_i + 1] if name_i + 1 < data_start else ()
    cols: dict[int, tuple[str, str]] = {}
    for idx in range(1, len(names)):
        nm = names[idx]
        if isinstance(nm, str) and nm.strip():
            unit = unit_row[idx] if idx < len(unit_row) else None
            cols[idx] = (nm.strip(), (unit.strip() if isinstance(unit, str) else ""))
    series = []
    for row in rows[data_start:]:
        c0 = row[0] if row else None
        m = _DATE.match(c0) if isinstance(c0, str) else None
        if not m:
            continue
        if not (1 <= int(m.group(2)) <= 12):   # Pink Sheet months are 01-12
            continue
        date = f"{m.group(1)}-{m.group(2)}"
        vals = {}
        for idx, (nm, _u) in cols.items():
            fv = _num(row[idx]) if idx < len(row) else None
            if fv is not None:
                vals[nm] = fv
        series.append({"date": date, "values": vals})
    series.sort(key=lambda x: x["date"])
    return {"columns": {nm: u for nm, u in cols.values()}, "series": series}


async def _load() -> None:
    if _CACHE["prices"] and (time.time() - _CACHE["ts"] < CACHE_TTL):
        return
    if load_workbook is None:
        raise RuntimeError("openpyxl not installed.")
    async with httpx.AsyncClient(timeout=90.0, follow_redirects=True) as c:
        r = await c.get(PINK_URL, headers={"User-Agent": "worldbank-pinksheet-mcp/1.0"})
    if r.status_code >= 400:
        raise RuntimeError(f"Pink Sheet download {r.status_code}. If persistent, set "
                           "WORLDBANK_PINK_URL to the current xlsx link.")
    wb = load_workbook(io.BytesIO(r.content), read_only=True, data_only=True)
    prices = indices = None
    for name in wb.sheetnames:
        low = name.lower()
        rows = list(wb[name].iter_rows(values_only=True))
        if "price" in low and prices is None:
            prices = _parse_sheet(rows)
        elif "indic" in low and indices is None:
            indices = _parse_sheet(rows)
    if prices is None:   # fallback: first sheet
        prices = _parse_sheet(list(wb[wb.sheetnames[0]].iter_rows(values_only=True)))
    _CACHE.update(ts=time.time(), prices=prices, indices=indices)


def _match(query: str, names: list[str]) -> list[str]:
    q = query.strip().lower()
    exact = [n for n in names if n.lower() == q]
    if exact:
        return exact
    sub = [n for n in names if q in n.lower()]
    if sub:
        return sub
    toks = set(q.split())
    return [n for n in names if toks & set(n.lower().replace(",", " ").split())]


def _range_read(series: list[dict], col: str) -> dict:
    pts = [{"date": s["date"], "value": s["values"][col]}
           for s in series if col in s["values"]]
    if not pts:
        return {"found": False}
    window = int(RANGE_YEARS * 12)
    recent = pts[-window:] if len(pts) > window else pts
    vals = [p["value"] for p in recent]
    latest, hi, lo = vals[-1], max(vals), min(vals)
    pos = round((latest - lo) / (hi - lo) * 100, 1) if hi > lo else 100.0
    if latest >= hi:
        verdict = f"AT/BREAKING {RANGE_YEARS:.0f}-yr HIGH"
    elif latest <= lo:
        verdict = f"AT {RANGE_YEARS:.0f}-yr LOW"
    elif pos >= 90:
        verdict = "near multi-year high"
    elif pos <= 10:
        verdict = "near multi-year low"
    else:
        verdict = "mid-range"
    return {"found": True, "points": pts,
            "range_years": RANGE_YEARS,
            "multi_year_high": hi, "multi_year_low": lo,
            "range_position_pct": pos, "verdict": verdict,
            "pct_from_high": round((latest / hi - 1) * 100, 1) if hi else None,
            "pct_above_low": round((latest / lo - 1) * 100, 1) if lo else None}


# ----------------------------------------------------------------------------
# Tools
# ----------------------------------------------------------------------------

@mcp.tool()
async def commodity_price(commodity: str, months: int = 36) -> dict:
    """A named commodity's price history with a multi-year range read.

    Args:
        commodity: Pink Sheet commodity name or fragment, e.g. "Crude oil, Brent",
                   "Nickel", "gold", "Wheat, US HRW".
        months: How many recent months to return (default 36).
    Returns:
        Recent monthly prices, the unit, and where it sits in its multi-year
        range (the breakout / mid-range read used by CSR + the bottleneck lens).
    """
    try:
        await _load()
    except RuntimeError as e:
        return {"commodity": commodity, "found": False, "note": str(e)}
    prices = _CACHE["prices"]
    if not prices:
        return {"commodity": commodity, "found": False,
                "note": "Could not parse the Pink Sheet workbook."}
    names = list(prices["columns"])
    hits = _match(commodity, names)
    if not hits:
        return {"commodity": commodity, "found": False,
                "note": "No matching commodity. Use list_series to see names.",
                "examples": names[:12]}
    if len(hits) > 1 and not any(h.lower() == commodity.strip().lower() for h in hits):
        return {"commodity": commodity, "found": False,
                "note": "Ambiguous — multiple matches. Pick one exactly.",
                "matches": hits[:12]}
    col = hits[0]
    rr = _range_read(prices["series"], col)
    if not rr["found"]:
        return {"commodity": col, "found": False, "note": "No data for that series."}
    pts = rr["points"]
    return {
        "commodity": col, "unit": prices["columns"].get(col), "found": True,
        "latest_date": pts[-1]["date"], "latest_price": pts[-1]["value"],
        "multi_year_high": rr["multi_year_high"], "multi_year_low": rr["multi_year_low"],
        "range_position_pct": rr["range_position_pct"], "verdict": rr["verdict"],
        "pct_from_high": rr["pct_from_high"], "pct_above_low": rr["pct_above_low"],
        "observations": pts[-months:],
        "note": "range_position_pct: 0 = at multi-year low, 100 = at high. "
                "A breakout on a non-exchange input is the CSR Gate-1 context.",
        "pit_note": "Pink Sheet is revised (PIT_PARTIAL); snapshot commodity+month.",
    }


@mcp.tool()
async def commodity_index(index: str = "Energy", months: int = 36) -> dict:
    """A Pink Sheet commodity price index over time, with a trend read.

    Args:
        index: Index name or fragment, e.g. "Energy", "Metals & Minerals",
               "Agriculture", "Precious Metals", "Non-energy".
        months: Recent months to return (default 36).
    Returns:
        The index series and where it sits in its multi-year range.
    """
    try:
        await _load()
    except RuntimeError as e:
        return {"index": index, "found": False, "note": str(e)}
    idx = _CACHE["indices"]
    if not idx:
        return {"index": index, "found": False,
                "note": "Monthly Indices sheet not found in the workbook."}
    names = list(idx["columns"])
    hits = _match(index, names)
    if not hits:
        return {"index": index, "found": False,
                "note": "No matching index.", "available": names}
    col = hits[0]
    rr = _range_read(idx["series"], col)
    if not rr["found"]:
        return {"index": col, "found": False, "note": "No data."}
    pts = rr["points"]
    return {"index": col, "found": True, "base": "2010=100 (typical)",
            "latest_date": pts[-1]["date"], "latest_value": pts[-1]["value"],
            "range_position_pct": rr["range_position_pct"], "verdict": rr["verdict"],
            "observations": pts[-months:]}


@mcp.tool()
async def list_series() -> dict:
    """List the available Pink Sheet commodity names (with units) and index names."""
    try:
        await _load()
    except RuntimeError as e:
        return {"found": False, "note": str(e)}
    prices = _CACHE["prices"] or {"columns": {}}
    idx = _CACHE["indices"] or {"columns": {}}
    return {"found": True,
            "commodity_count": len(prices["columns"]),
            "commodities": [{"name": n, "unit": u} for n, u in prices["columns"].items()],
            "indices": list(idx["columns"]),
            "latest_month": (prices.get("series") or [{}])[-1].get("date")}


# ----------------------------------------------------------------------------
# Entry point
# ----------------------------------------------------------------------------

if __name__ == "__main__":
    import sys
    print(f"[worldbank-pinksheet] build-1 | dns_rebinding_protection="
          f"{_security.enable_dns_rebinding_protection} | "
          f"openpyxl={'ok' if load_workbook else 'MISSING'} | "
          f"transport={os.environ.get('MCP_TRANSPORT', 'stdio')}",
          file=sys.stderr, flush=True)
    transport = os.environ.get("MCP_TRANSPORT", "stdio").lower()
    if transport in ("http", "streamable-http", "streamable_http"):
        mcp.settings.host = os.environ.get("HOST", "0.0.0.0")
        mcp.settings.port = int(os.environ.get("PORT", "8000"))
        mcp.run(transport="streamable-http")
    else:
        mcp.run(transport="stdio")
