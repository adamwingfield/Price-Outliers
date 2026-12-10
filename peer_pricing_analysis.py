#!/usr/bin/env python3
"""
Peer-Matched Offer Pricing Analysis
===================================

Takes two Excel files:
  1. Sales history  - component (L5 Product Brand) level, by customer, 12 months, including
                      net sales, units, standard COGS and the total value at list price
  2. Offer          - component level offer for ONE customer with expected 12M unit volumes

Identifies peer customers comparable to the offer customer (per Product Group) using
  * customer volume, measured as 12-month revenue value at LIST price (within the Product
    Group by default, or across all Product Groups). List value is used rather than units
    because it is comparable across products of very different unit prices and is not
    distorted by the discount each customer has already been given.
  * Customer Type
  * GPO / Buying Group membership (with partial credit for same IDN parent)
  * Avalanche Segment (per Product Group, with partial credit for adjacent tiers)
and recommends a Floor / Typical / Target net price for every offer line from the
similarity-weighted distribution of peer net prices, with the equivalent discount off list.

The offer customer's list value is taken from the offer file if it contains a list value or
unit list price column; otherwise expected units are valued at the customer's own historical
list price per unit for that component, falling back to the market average list price per unit.

Usage
-----
  python peer_pricing_analysis.py                       # file pickers (GUI)
  python peer_pricing_analysis.py history.xlsx offer.xlsx [-o result.xlsx] [options]
  python peer_pricing_analysis.py --help                # all tunable parameters

Requirements: Python 3.9+, pandas, numpy, openpyxl  (tkinter only for the file pickers)
"""
from __future__ import annotations

import argparse
import os
import re
import sys
from dataclasses import dataclass
from datetime import datetime

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------------
# Configuration (defaults - all can be overridden on the command line)
# ----------------------------------------------------------------------------------
@dataclass
class Config:
    w_volume: float = 40.0          # similarity weights (re-normalised to 100)
    w_cust_type: float = 20.0
    w_gpo: float = 20.0
    w_avalanche: float = 20.0
    volume_scope: str = "group"     # list value within the product group ("group") or across all groups ("total")
    volume_band: float = 4.0        # list-value ratio at which volume similarity reaches 0
    idn_partial: float = 0.5        # credit when GPO differs but IDN parent matches
    adjacent_aval: float = 0.5      # credit for avalanche segments one tier apart
    close_threshold: float = 75.0   # tier 1 "close peers" min score
    broad_threshold: float = 50.0   # tier 2 "broad peers" min score
    min_peers: int = 5              # min peers required to accept a tier
    p_floor: float = 25.0           # percentiles of the weighted peer price distribution
    p_typical: float = 50.0
    p_target: float = 75.0
    outlier_iqr: float = 1.5        # log-price IQR fence for market outliers (0 = off)
    weight_by_qty: bool = True      # price weight = score x component-quantity proximity (else score only)
    qty_band: float = 4.0           # component quantity ratio that defines the proximity curve width
    min_qty_weight: float = 0.01    # floor on the component-quantity proximity factor
    use_material_group: bool = True # price key = L5 + Material Group (falls back to L5)


AVAL_RANK = {"PLATINUM": 4, "GOLD": 3, "SILVER": 2, "BRONZE": 1}
UNKNOWN = {"", "--", "NONE", "NOT LISTED", "NAN", "N/A"}

COL_ALIASES = {
    "customer": ["customer"],
    "cust_type": ["customer type"],
    "gpo": ["gpo / buying grp 1", "gpo", "buying grp 1", "gpo / buying group 1"],
    "idn": ["idn parent / buying grp 2", "idn parent", "buying grp 2"],
    "pg": ["product group"],
    "ms": ["market segment"],
    "mg": ["material group"],
    "pt": ["product type"],
    "l5": ["l5 product brand", "l5"],
    "aval": ["avalanche segment", "avalanche"],
    "qty": ["selling uom invoice qty", "invoice qty", "qty", "quantity", "expected qty",
            "expected 12m qty", "expected volume", "volume"],
    "asp": ["net asp", "asp", "net price"],
    "net": ["net total", "net sales"],
    "cogs": ["standard cogs", "std cogs"],
    "list": ["list price total value", "list total value", "list price value", "total list value",
             "list value", "list price total", "expected 12m list value"],
    "list_unit": ["list price", "unit list price", "list unit price", "list price per unit"],
}
TEXT_KEYS = ("customer", "cust_type", "gpo", "idn", "pg", "ms", "mg", "pt", "l5", "aval")
OFFER_PRICE_ALIASES = ["offer price", "proposed price", "price", "net price", "offer asp", "net asp"]


# ----------------------------------------------------------------------------------
# Loading
# ----------------------------------------------------------------------------------
def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s)).strip().lower()


def read_table(path: str) -> pd.DataFrame:
    """Find the sheet / header row containing 'L5 Product Brand' and return a DataFrame."""
    xl = pd.ExcelFile(path)
    for sh in xl.sheet_names:
        raw = pd.read_excel(xl, sheet_name=sh, header=None, nrows=25)
        for i, row in raw.iterrows():
            if any(_norm(v) in COL_ALIASES["l5"] for v in row.values):
                df = pd.read_excel(xl, sheet_name=sh, header=i)
                df.columns = [str(c).strip() for c in df.columns]
                return df.dropna(how="all")
    raise ValueError(f"No sheet with an 'L5 Product Brand' header found in {os.path.basename(path)}")


def map_columns(df: pd.DataFrame, label: str, required) -> dict:
    """Map internal keys to the file's column names (case/space-insensitive); raise if a required key is missing."""
    lookup = {_norm(c): c for c in df.columns}
    out = {}
    for key, aliases in COL_ALIASES.items():
        hit = next((lookup[a] for a in aliases if a in lookup), None)
        if hit is not None:
            out[key] = hit
    missing = [COL_ALIASES[k][0].title() for k in required if k not in out]
    if missing:
        raise ValueError(f"{label}: missing required column(s): {', '.join(missing)}")
    return out


def clean_text(s: pd.Series) -> pd.Series:
    return s.fillna("--").astype(str).str.strip().replace({"": "--", "nan": "--"})


def cust_id(name: str) -> str:
    m = re.search(r"\((\d+)\)\s*$", str(name))
    return m.group(1).lstrip("0") if m else _norm(name)


def aval_clean(v: str) -> str:
    v = str(v).strip().upper()
    return "UNKNOWN" if v in UNKNOWN else v


# ----------------------------------------------------------------------------------
# Analysis helpers
# ----------------------------------------------------------------------------------
def wpercentile(values, weights, q):
    v, w = np.asarray(values, float), np.asarray(weights, float)
    if len(v) == 0:
        return np.nan
    if len(v) == 1:
        return v[0]
    o = np.argsort(v)
    v, w = v[o], w[o]
    cw = (np.cumsum(w) - 0.5 * w) / w.sum()
    return float(np.interp(q / 100.0, cw, v))


def volume_score(peer, target, band):
    """Customer-size similarity on list value: 1.0 when equal, falling linearly in log space to 0 at `band` x apart."""
    if target <= 0 or peer <= 0 or np.isnan(peer) or np.isnan(target):
        return 0.0
    return max(0.0, 1.0 - abs(np.log(peer / target)) / np.log(band))


def aval_score(peer, target, adj):
    if target not in AVAL_RANK or peer not in AVAL_RANK:
        return 0.0
    d = abs(AVAL_RANK[peer] - AVAL_RANK[target])
    return 1.0 if d == 0 else (adj if d == 1 else 0.0)


def qty_proximity(peer_qty, target_qty, cfg):
    """Gaussian proximity in log space on the specific component's units:
    1.0 at equal quantity, ~0.6 at qty_band x apart, floored at min_qty_weight."""
    if target_qty <= 0:
        return pd.Series(1.0, index=peer_qty.index)
    z = np.log(peer_qty.clip(lower=1e-9) / target_qty) / np.log(cfg.qty_band)
    return np.exp(-0.5 * z ** 2).clip(lower=cfg.min_qty_weight)


def gpo_label(g):
    return "NO GPO" if str(g).strip() in UNKNOWN else str(g).strip()


# ----------------------------------------------------------------------------------
# Core
# ----------------------------------------------------------------------------------
@dataclass
class Result:
    target: dict
    profile_rows: list
    recs: pd.DataFrame
    peers: pd.DataFrame
    detail: pd.DataFrame
    dq: list
    cfg: Config
    files: tuple
    has_offer_price: bool = False


def run_analysis(hist_path: str, offer_path: str, cfg: Config) -> Result:
    dq = []

    # ---- sales history -------------------------------------------------------------
    H = read_table(hist_path)
    hc = map_columns(H, "Sales history", required=("customer", "pg", "l5", "qty", "list"))
    if "net" not in hc and "asp" not in hc:
        raise ValueError("Sales history: missing required column 'Net Total' (or 'Net ASP')")
    h = pd.DataFrame({k: H[c] for k, c in hc.items()})
    for k in TEXT_KEYS:
        h[k] = clean_text(h[k]) if k in h else "--"
    h["qty"] = pd.to_numeric(h["qty"], errors="coerce").fillna(0)
    h["net"] = pd.to_numeric(h["net"] if "net" in h else pd.to_numeric(h["asp"], errors="coerce") * h["qty"],
                             errors="coerce").fillna(0)
    h["cogs"] = pd.to_numeric(h["cogs"], errors="coerce").abs().fillna(0) if "cogs" in h else 0.0
    h["list"] = pd.to_numeric(h["list"], errors="coerce").fillna(0)
    h["aval"] = h["aval"].map(aval_clean)
    h["cid"] = h["customer"].map(cust_id)
    h["key"] = h["l5"] + (" || " + h["mg"] if cfg.use_material_group else "")
    dq.append(("Sales history rows read", len(h)))
    dq.append(("  rows with positive quantity but no list price value", int(((h["qty"] > 0) & (h["list"] <= 0)).sum())))

    # ---- offer ---------------------------------------------------------------------
    O = read_table(offer_path)
    oc = map_columns(O, "Offer", required=("customer", "pg", "l5", "qty"))
    o = pd.DataFrame({k: O[c] for k, c in oc.items() if k in TEXT_KEYS or k == "qty"})
    for k in TEXT_KEYS:
        o[k] = clean_text(o[k]) if k in o else "--"
    o["qty"] = pd.to_numeric(o["qty"], errors="coerce").fillna(0)
    o["aval"] = o["aval"].map(aval_clean)
    o["offer_list"] = pd.to_numeric(O[oc["list"]], errors="coerce").values if "list" in oc else np.nan
    o["offer_list_unit"] = pd.to_numeric(O[oc["list_unit"]], errors="coerce").values if "list_unit" in oc else np.nan
    lookup = {_norm(c): c for c in O.columns}
    pcol = next((lookup[a] for a in OFFER_PRICE_ALIASES if a in lookup), None)
    o["offer_price"] = pd.to_numeric(O[pcol], errors="coerce").values if pcol else np.nan
    o = o[o["l5"] != "--"].reset_index(drop=True)
    o["line"] = np.arange(1, len(o) + 1)
    o["key"] = o["l5"] + (" || " + o["mg"] if cfg.use_material_group else "")
    if o["customer"].nunique() > 1:
        dq.append(("WARNING: offer file has >1 customer - first one used as target", o["customer"].nunique()))

    # ---- target customer profile -------------------------------------------------
    first = o.iloc[0]
    tgt_name, tgt_id = first["customer"], cust_id(first["customer"])
    th = h[h["cid"] == tgt_id]

    def pick(k):
        v = first[k]
        if v == "--" and len(th):
            v = th[k].mode().iat[0]
        return v
    target = dict(name=tgt_name, cid=tgt_id, cust_type=pick("cust_type"), gpo=pick("gpo"),
                  idn=pick("idn"), in_history=len(th) > 0)

    # ---- aggregate history to customer x component -----------------------------------
    g = (h.groupby(["cid", "customer", "pg", "l5", "mg", "key"], as_index=False)
           .agg(qty=("qty", "sum"), net=("net", "sum"), cogs=("cogs", "sum"), list=("list", "sum")))
    valid = (g["qty"] > 0) & (g["net"] > 0)
    dq.append(("Customer x component combinations", len(g)))
    dq.append(("  excluded from pricing: zero/negative net qty or net sales (returns, credits, free goods)",
               int((~valid).sum())))
    g = g[valid].copy()
    g["asp"] = g["net"] / g["qty"]

    # market price outliers (log-price IQR fence per component, excluding target)
    g["outlier"] = False
    if cfg.outlier_iqr > 0:
        for _, idx in g[g["cid"] != tgt_id].groupby("key").groups.items():
            lp = np.log(g.loc[idx, "asp"])
            if len(lp) >= 8:
                q1, q3 = lp.quantile([.25, .75])
                f = cfg.outlier_iqr * (q3 - q1)
                g.loc[idx, "outlier"] = (lp < q1 - f) | (lp > q3 + f)
    dq.append(("  flagged as price outliers and excluded from peer pricing", int(g["outlier"].sum())))
    gm = g[~g["outlier"]]

    # unit standard cost and unit list price per component (market-wide), with L5-level fallbacks
    def per_unit(df, col, by):
        d = df[df[col] > 0]
        return (d.groupby(by)[col].sum() / d.groupby(by)["qty"].sum())
    unit_cost, unit_cost_l5 = per_unit(g, "cogs", "key"), per_unit(g, "cogs", "l5")
    list_unit, list_unit_l5 = per_unit(g, "list", "key"), per_unit(g, "list", "l5")
    tcur = g[g["cid"] == tgt_id]
    own_list_unit, own_list_unit_l5 = per_unit(tcur, "list", "key"), per_unit(tcur, "list", "l5")

    # ---- offer list value (the offer customer's forward-looking 12M volume) ----------
    def offer_list_unit(r):
        if pd.notna(r["offer_list"]) and r["qty"] > 0:
            return r["offer_list"] / r["qty"], "Offer file (list value)"
        if pd.notna(r["offer_list_unit"]):
            return r["offer_list_unit"], "Offer file (list price)"
        for src, lab, k in ((own_list_unit, "Customer history", "key"), (own_list_unit_l5, "Customer history (L5)", "l5"),
                            (list_unit, "Market average", "key"), (list_unit_l5, "Market average (L5)", "l5")):
            if r[k] in src.index:
                return src[r[k]], lab
        return np.nan, "Not available"
    lu = o.apply(offer_list_unit, axis=1, result_type="expand")
    o["list_unit"], o["list_src"] = lu[0].astype(float), lu[1]
    o["vol"] = (o["qty"] * o["list_unit"]).fillna(0)
    for src, n in o["list_src"].value_counts().items():
        dq.append((f"Offer lines - list price source: {src}", int(n)))

    # ---- customer profiles (per product group) -------------------------------------
    hp = h[h["qty"] > 0]
    attrs = hp.groupby("cid").agg(customer=("customer", "first"),
                                  cust_type=("cust_type", lambda s: s.mode().iat[0]),
                                  gpo=("gpo", lambda s: s.mode().iat[0]),
                                  idn=("idn", lambda s: s.mode().iat[0]))
    av = (h.groupby(["cid", "pg", "aval"])["net"].sum().reset_index()
            .sort_values("net", ascending=False).drop_duplicates(["cid", "pg"])
            .set_index(["cid", "pg"])["aval"])
    # customer volume = 12M list value, net of returns/credits (all history rows), floored at 0
    pg_vol = h.groupby(["cid", "pg"])["list"].sum().clip(lower=0)
    tot_vol = pg_vol.groupby(level=0).sum()

    tgt_pg_vol = o.groupby("pg")["vol"].sum().to_dict()
    tgt_total = sum(tgt_pg_vol.values())
    if target["in_history"] and tgt_id in pg_vol.index.get_level_values(0):
        tgt_total += sum(v for pg_, v in pg_vol.loc[tgt_id].items() if pg_ not in tgt_pg_vol)  # groups not offered

    # ---- peer scoring per product group --------------------------------------------
    peer_rows, profile_rows = [], []
    for pg_ in o["pg"].unique():
        t_av = o.loc[o["pg"] == pg_, "aval"].mode().iat[0]
        if t_av == "UNKNOWN" and (tgt_id, pg_) in av.index:
            t_av = aval_clean(av.loc[(tgt_id, pg_)])
        t_vol = tgt_pg_vol.get(pg_, 0) if cfg.volume_scope == "group" else tgt_total
        w = {"volume": cfg.w_volume if t_vol > 0 else 0,
             "customer type": cfg.w_cust_type if target["cust_type"] != "--" else 0,
             "GPO": cfg.w_gpo, "avalanche": cfg.w_avalanche if t_av in AVAL_RANK else 0}
        wsum = sum(w.values()) or 1
        profile_rows.append(dict(pg=pg_, aval=t_av, vol=t_vol, lines=int((o["pg"] == pg_).sum()),
                                 dims_used=", ".join(k for k, v in w.items() if v > 0)))
        for c in (c for c in g.loc[g["pg"] == pg_, "cid"].unique() if c != tgt_id):
            a = attrs.loc[c]
            p_av = aval_clean(av.get((c, pg_), "UNKNOWN"))
            p_vol = pg_vol.get((c, pg_), 0) if cfg.volume_scope == "group" else tot_vol.get(c, 0)
            s_vol = volume_score(p_vol, t_vol, cfg.volume_band)
            s_type = 1.0 if a["cust_type"] == target["cust_type"] else 0.0
            if gpo_label(a["gpo"]) == gpo_label(target["gpo"]):
                s_gpo = 1.0
            elif str(a["idn"]) not in UNKNOWN and a["idn"] == target["idn"]:
                s_gpo = cfg.idn_partial
            else:
                s_gpo = 0.0
            s_av = aval_score(p_av, t_av, cfg.adjacent_aval)
            score = 100 * (w["volume"] * s_vol + w["customer type"] * s_type + w["GPO"] * s_gpo
                           + w["avalanche"] * s_av) / wsum
            tier = 1 if score >= cfg.close_threshold else (2 if score >= cfg.broad_threshold else 3)
            peer_rows.append(dict(pg=pg_, cid=c, customer=a["customer"], cust_type=a["cust_type"],
                                  gpo=a["gpo"], idn=a["idn"], aval=p_av, vol=p_vol,
                                  vol_ratio=p_vol / t_vol if t_vol else np.nan,
                                  s_vol=s_vol, s_type=s_type, s_gpo=s_gpo, s_aval=s_av,
                                  score=round(score, 1), tier=tier))
    peers = pd.DataFrame(peer_rows)
    score_map = peers.set_index(["pg", "cid"])[["score", "tier"]]

    # ---- price recommendations ----------------------------------------------------
    tier_name = {1: "Tier 1 - Close peers", 2: "Tier 2 - Broad peers", 3: "Tier 3 - Market (all customers)"}
    conf_name = {1: "High", 2: "Medium", 3: "Low"}
    recs, details = [], []
    for _, r in o.iterrows():
        pool = gm[(gm["key"] == r["key"]) & (gm["cid"] != tgt_id)]
        basis = "L5 + Material Group" if cfg.use_material_group else "L5"
        if len(pool) < cfg.min_peers and cfg.use_material_group:
            alt = gm[(gm["l5"] == r["l5"]) & (gm["cid"] != tgt_id)]
            alt = alt.groupby(["cid", "customer", "pg"], as_index=False).agg(qty=("qty", "sum"), net=("net", "sum"))
            alt["asp"] = alt["net"] / alt["qty"]
            if len(alt) > len(pool):
                pool, basis = alt, "L5 only (all material groups)"
        pool = pool.merge(score_map.loc[r["pg"]].reset_index() if r["pg"] in score_map.index.get_level_values(0)
                          else pd.DataFrame(columns=["cid", "score", "tier"]), on="cid", how="left")
        pool["score"] = pool["score"].fillna(0)
        pool["tier"] = pool["tier"].fillna(3).astype(int)
        chosen, sel = None, pool.iloc[0:0]
        for t in (1, 2, 3):
            s = pool[pool["tier"] <= t]
            if len(s) >= cfg.min_peers or (t == 3 and len(s) > 0):
                chosen, sel = t, s
                break
        rec = dict(line=r["line"], pg=r["pg"], ms=r["ms"], mg=r["mg"], pt=r["pt"], l5=r["l5"], aval=r["aval"],
                   qty=r["qty"], offer_price=r["offer_price"], list_unit=r["list_unit"], list_src=r["list_src"],
                   basis=basis)
        cur = tcur[tcur["key"] == r["key"]]
        if cur.empty:
            cur = tcur[tcur["l5"] == r["l5"]]
        rec["cur_qty"] = cur["qty"].sum() if len(cur) else np.nan
        rec["cur_asp"] = cur["net"].sum() / cur["qty"].sum() if len(cur) else np.nan
        uc = unit_cost.get(r["key"], np.nan)
        rec["unit_cost"] = uc if pd.notna(uc) else unit_cost_l5.get(r["l5"], np.nan)
        flags = []
        if chosen is None:
            rec.update(tier="No peer data", conf="None", n=0, peer_units=0,
                       pmin=np.nan, floor=np.nan, typ=np.nan, tgt=np.nan, pmax=np.nan, qty_pct=np.nan)
            flags.append("No peer purchases of this component - price manually")
        else:
            sc = sel["score"].clip(lower=1.0)
            prox = qty_proximity(sel["qty"], r["qty"], cfg) if cfg.weight_by_qty else pd.Series(1.0, index=sel.index)
            wts = sc * prox
            n = len(sel)
            rec.update(tier=tier_name[chosen], conf=conf_name[chosen] if n >= cfg.min_peers else "Very Low",
                       n=n, peer_units=sel["qty"].sum(), pmin=sel["asp"].min(), pmax=sel["asp"].max(),
                       floor=wpercentile(sel["asp"], wts, cfg.p_floor),
                       typ=wpercentile(sel["asp"], wts, cfg.p_typical),
                       tgt=wpercentile(sel["asp"], wts, cfg.p_target),
                       qty_pct=100.0 * (sel["qty"] < r["qty"]).mean() + 50.0 * (sel["qty"] == r["qty"]).mean())
            if n < cfg.min_peers:
                flags.append(f"Only {n} peer(s) - indicative only")
            if chosen == 3:
                flags.append("Insufficient close/broad peers - market-wide range used")
            for i, p in sel.iterrows():
                details.append(dict(line=r["line"], l5=r["l5"], mg=r["mg"], customer=p["customer"],
                                    score=p["score"], tier=int(p["tier"]), qty=p["qty"], asp=p["asp"],
                                    qty_prox=float(prox.loc[i]), weight=float(wts.loc[i])))
        if pd.notna(rec["unit_cost"]) and pd.notna(rec["floor"]) and rec["floor"] < rec["unit_cost"]:
            flags.append("Floor price below standard unit cost")
        if r["qty"] <= 0:
            flags.append("No expected volume on offer line")
        if pd.isna(r["list_unit"]):
            flags.append("No list price available - line excluded from list-value volume")
        rec["flags"] = "; ".join(flags)
        recs.append(rec)
    return Result(target=target, profile_rows=profile_rows, recs=pd.DataFrame(recs), peers=peers,
                  detail=pd.DataFrame(details), dq=dq, cfg=cfg, files=(hist_path, offer_path),
                  has_offer_price=o["offer_price"].notna().any())


# ----------------------------------------------------------------------------------
# Excel output
# ----------------------------------------------------------------------------------
FONT = "Arial"
NAVY = "1F3864"
F_HDR = Font(name=FONT, bold=True, color="FFFFFF", size=10)
F_B = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_IN = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_TITLE = Font(name=FONT, size=14, bold=True, color=NAVY)
FILL_HDR = PatternFill("solid", start_color=NAVY)
FILL_SUB = PatternFill("solid", start_color="D9E1F2")
FILL_IN = PatternFill("solid", start_color="FFF2CC")
FILL_FLOOR = PatternFill("solid", start_color="FCE4D6")
FILL_TYP = PatternFill("solid", start_color="E2EFDA")
FILL_TGT = PatternFill("solid", start_color="DDEBF7")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM = '#,##0.00;(#,##0.00);"-"'
INT = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'


def _header(ws, row, headers, widths=None, fills=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=j, value=h)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if fills and j in fills:
            c.fill = fills[j]
            c.font = Font(name=FONT, bold=True, size=10, color="000000")
        if widths:
            ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]
    ws.row_dimensions[row].height = 42


def _landscape(ws):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _v(x):
    if x is None:
        return None
    if isinstance(x, (float, np.floating)) and np.isnan(x):
        return None
    if isinstance(x, np.integer):
        return int(x)
    if isinstance(x, np.floating):
        return float(x)
    return x


def write_workbook(res: Result, out_path: str):
    cfg, t = res.cfg, res.target
    wb = Workbook()
    ws_s = wb.active
    ws_s.title = "Summary"
    ws_r = wb.create_sheet("Price Recommendations")
    ws_p = wb.create_sheet("Peer Group")
    ws_d = wb.create_sheet("Peer Price Detail")
    ws_m = wb.create_sheet("Method & Data Quality")

    # ---------------- Price Recommendations ----------------
    R = ws_r
    R["A1"] = f"Peer-Matched Price Recommendations - {t['name']}"
    R["A1"].font = F_TITLE
    R["A2"] = ("Prices are net unit prices in the currency of the sales history. Yellow 'Proposed Price' cells are "
               "inputs (default = Typical); revenue, margin, discount-off-list and position columns recalculate automatically.")
    R["A2"].font = Font(name=FONT, size=9, italic=True)
    spec = [("Line", 6), ("Product Group", 12), ("Market Segment", 13), ("Material Group", 15), ("Product Type", 14),
            ("L5 Product Brand", 48), ("Avalanche Segment", 11), ("Expected 12M Qty", 10), ("List Unit Price", 11),
            ("Expected 12M List Value", 13), ("Current Net ASP (customer history)", 12), ("Current 12M Qty (history)", 11),
            ("Peer Basis", 22), ("Confidence", 11), ("# Peers", 8), ("Peer Units", 10), ("Peer Min Price", 10),
            ("Floor Price", 11), ("Typical Price", 11), ("Target Price", 11), ("Peer Max Price", 10),
            ("Est. Std Unit Cost", 11), ("Proposed Price", 12), ("Price Position", 15), ("Proposed vs Typical", 11),
            ("Current vs Typical", 11), ("Current Price Position", 15),
            ("Revenue @ Floor", 13), ("Revenue @ Typical", 13), ("Revenue @ Target", 13), ("Revenue @ Proposed", 13),
            ("Margin % @ Floor", 10), ("Margin % @ Typical", 10), ("Margin % @ Target", 10), ("Margin % @ Proposed", 10),
            ("Disc. off List @ Floor", 10), ("Disc. off List @ Typical", 10), ("Disc. off List @ Target", 10),
            ("Disc. off List @ Proposed", 10), ("Component Qty Percentile vs Peers", 11), ("Qty Guidance", 30),
            ("List Price Source", 18), ("Price Match Basis", 20), ("Flags", 45)]
    cols, widths = [c for c, _ in spec], [w for _, w in spec]
    HR = 4
    ci = {c: get_column_letter(i) for i, c in enumerate(cols, 1)}
    idx = {c: i for i, c in enumerate(cols, 1)}
    _header(R, HR, cols, widths, fills={idx["Floor Price"]: FILL_FLOOR, idx["Typical Price"]: FILL_TYP,
                                        idx["Target Price"]: FILL_TGT, idx["Proposed Price"]: FILL_IN})
    first = HR + 1
    for i, r in enumerate(res.recs.itertuples(index=False)):
        n = first + i
        L = lambda c: f"{ci[c]}{n}"
        vals = {"Line": r.line, "Product Group": r.pg, "Market Segment": r.ms, "Material Group": r.mg,
                "Product Type": r.pt, "L5 Product Brand": r.l5, "Avalanche Segment": r.aval,
                "Expected 12M Qty": r.qty, "List Unit Price": r.list_unit, "List Price Source": r.list_src,
                "Current Net ASP (customer history)": r.cur_asp,
                "Current 12M Qty (history)": r.cur_qty, "Peer Basis": r.tier, "Confidence": r.conf,
                "# Peers": r.n, "Peer Units": r.peer_units, "Peer Min Price": r.pmin, "Floor Price": r.floor,
                "Typical Price": r.typ, "Target Price": r.tgt, "Peer Max Price": r.pmax,
                "Est. Std Unit Cost": r.unit_cost,
                "Component Qty Percentile vs Peers": r.qty_pct / 100 if pd.notna(r.qty_pct) else None,
                "Price Match Basis": r.basis, "Flags": r.flags}
        for c, v in vals.items():
            R[L(c)] = _v(v)
        prop = r.offer_price if res.has_offer_price and pd.notna(r.offer_price) else None
        R[L("Proposed Price")] = _v(prop) if prop is not None else (f"={L('Typical Price')}" if pd.notna(r.typ) else None)
        P, F, T, G, Q = L("Proposed Price"), L("Floor Price"), L("Typical Price"), L("Target Price"), L("Expected 12M Qty")
        C, U, QP = L("Current Net ASP (customer history)"), L("Est. Std Unit Cost"), L("Component Qty Percentile vs Peers")
        LU = L("List Unit Price")
        R[L("Expected 12M List Value")] = f'=IF({LU}="","",{Q}*{LU})'
        pos = lambda X: (f'=IF(OR({X}="",{F}=""),"",IF({X}<{F},"Below Floor",IF({X}<{T},"Floor to Typical",'
                         f'IF({X}<={G},"Typical to Target","Above Target"))))')
        R[L("Price Position")] = pos(P)
        R[L("Proposed vs Typical")] = f'=IF(OR({P}="",{T}=""),"",{P}/{T}-1)'
        R[L("Current vs Typical")] = f'=IF(OR({C}="",{T}=""),"",{C}/{T}-1)'
        R[L("Current Price Position")] = pos(C)
        for lab, src in (("Floor", F), ("Typical", T), ("Target", G), ("Proposed", P)):
            R[L(f"Revenue @ {lab}")] = f'=IF({src}="","",{Q}*{src})'
            R[L(f"Margin % @ {lab}")] = f'=IF(OR({src}="",{U}=""),"",IF({src}<=0,"",1-{U}/{src}))'
            R[L(f"Disc. off List @ {lab}")] = f'=IF(OR({src}="",{LU}=""),"",IF({LU}<=0,"",1-{src}/{LU}))'
        R[L("Qty Guidance")] = (f'=IF({QP}="","",IF({QP}>=0.75,"High quantity vs peers - Typical-to-Floor justifiable",'
                                f'IF({QP}<=0.25,"Low quantity vs peers - hold Typical-to-Target","In line with peers - anchor at Typical")))')
        for j in range(1, len(cols) + 1):
            c = R.cell(row=n, column=j)
            c.font, c.border = F_B, BOX
        R[P].font, R[P].fill = F_IN, FILL_IN
        R[F].fill, R[T].fill, R[G].fill = FILL_FLOOR, FILL_TYP, FILL_TGT
    last = first + len(res.recs) - 1
    tot = last + 1
    R[f"A{tot}"] = "TOTAL"
    for c in ("Expected 12M Qty", "Expected 12M List Value", "Revenue @ Floor", "Revenue @ Typical", "Revenue @ Target",
              "Revenue @ Proposed"):
        R[f"{ci[c]}{tot}"] = f"=SUM({ci[c]}{first}:{ci[c]}{last})"
    LUr, LVt = f"{ci['List Unit Price']}{first}:{ci['List Unit Price']}{last}", f"{ci['Expected 12M List Value']}{tot}"
    for lab in ("Floor", "Typical", "Target", "Proposed"):
        rv = ci[f"Revenue @ {lab}"]
        R[f"{ci[f'Margin % @ {lab}']}{tot}"] = (
            f'=IF({rv}{tot}=0,"",1-SUMPRODUCT({ci["Expected 12M Qty"]}{first}:{ci["Expected 12M Qty"]}{last},'
            f'{ci["Est. Std Unit Cost"]}{first}:{ci["Est. Std Unit Cost"]}{last},'
            f'--({rv}{first}:{rv}{last}<>""))/{rv}{tot})')
        # overall discount off list, over lines that have both a list price and a price at this point
        R[f"{ci[f'Disc. off List @ {lab}']}{tot}"] = (
            f'=IF(SUMIFS({ci["Expected 12M List Value"]}{first}:{ci["Expected 12M List Value"]}{last},'
            f'{rv}{first}:{rv}{last},">0")=0,"",1-SUMIFS({rv}{first}:{rv}{last},{LUr},">0")/'
            f'SUMIFS({ci["Expected 12M List Value"]}{first}:{ci["Expected 12M List Value"]}{last},{rv}{first}:{rv}{last},">0"))')
    for j in range(1, len(cols) + 1):
        c = R.cell(row=tot, column=j)
        c.font, c.fill, c.border = F_BOLD, FILL_SUB, BOX
    # number formats
    for c in cols:
        fmt = None
        if c in ("Expected 12M Qty", "Current 12M Qty (history)", "# Peers", "Peer Units"):
            fmt = INT
        elif "Price" in c or "ASP" in c or "Cost" in c:
            fmt = NUM
        elif c.startswith("Revenue") or c == "Expected 12M List Value":
            fmt = '#,##0;(#,##0);"-"'
        elif c.startswith(("Margin", "Disc.", "Component Qty")) or c.endswith("vs Typical"):
            fmt = PCT
        if fmt:
            for n in range(first, tot + 1):
                R[f"{ci[c]}{n}"].number_format = fmt
    for n in range(first, last + 1):
        for c in ("L5 Product Brand", "Flags", "Qty Guidance", "Peer Basis"):
            R[f"{ci[c]}{n}"].alignment = Alignment(wrap_text=True, vertical="top")
    rng = (f"{ci['Price Position']}{first}:{ci['Price Position']}{last} "
           f"{ci['Current Price Position']}{first}:{ci['Current Price Position']}{last}")
    R.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Below Floor"'],
                                 fill=PatternFill("solid", start_color="F8CBAD"), font=Font(name=FONT, color="9C0006", bold=True)))
    R.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"Above Target"'],
                                 fill=PatternFill("solid", start_color="C6EFCE")))
    crng = f"{ci['Confidence']}{first}:{ci['Confidence']}{last}"
    for val, col in (("High", "C6EFCE"), ("Medium", "FFEB9C"), ("Low", "F8CBAD"), ("Very Low", "F4B084"), ("None", "D9D9D9")):
        R.conditional_formatting.add(crng, CellIsRule(operator="equal", formula=[f'"{val}"'],
                                     fill=PatternFill("solid", start_color=col)))
    R[f"{ci['Proposed Price']}{HR}"].comment = Comment(
        "Input cell. Defaults to the Typical price (or the offer file price, if one was supplied). "
        "Overwrite to test a negotiated price.", "Peer Pricing Tool")
    R.freeze_panes = f"{ci['Expected 12M Qty']}{first}"
    R[f"{ci['List Unit Price']}{HR}"].comment = Comment(
        "Unit list price used to value the offer volume. Source shown in 'List Price Source': offer file, "
        "the customer's own history for this component, or the market average.", "Peer Pricing Tool")
    R.auto_filter.ref = f"A{HR}:{ci['Flags']}{last}"
    _landscape(R)

    # ---------------- Summary ----------------
    S = ws_s
    S.column_dimensions["A"].width = 38
    S.column_dimensions["B"].width = 50
    for col in "CDEF":
        S.column_dimensions[col].width = 16
    S["A1"] = "Peer-Matched Offer Pricing Analysis"
    S["A1"].font = F_TITLE
    S["A2"] = f"Generated {datetime.now():%d %b %Y %H:%M}"
    S["A2"].font = Font(name=FONT, size=9, italic=True)
    rows = [("Offer customer", t["name"]), ("Customer Type", t["cust_type"]), ("GPO / Buying Grp 1", t["gpo"]),
            ("IDN Parent / Buying Grp 2", t["idn"]),
            ("Customer found in sales history", "Yes - current prices shown for reference" if t["in_history"] else "No"),
            ("Volume basis for peer matching", "12M revenue value at list price" +
             (" within each Product Group" if cfg.volume_scope == "group" else " across all Product Groups")),
            ("Sales history file", os.path.basename(res.files[0])), ("Offer file", os.path.basename(res.files[1]))]
    r0 = 4
    S.cell(row=r0, column=1, value="Offer Customer Profile").font = F_BOLD
    for i, (k, v) in enumerate(rows, r0 + 1):
        S.cell(row=i, column=1, value=k).font = F_B
        S.cell(row=i, column=2, value=v).font = F_B
    r = r0 + len(rows) + 2
    S.cell(row=r, column=1, value="Peer Matching by Product Group").font = F_BOLD
    r += 1
    for j, h in enumerate(["Product Group", "Avalanche Segment (offer)", "Offer Lines", "Matching Volume (12M List Value)", "Tier 1 Peers", "Tier 2 Peers"], 1):
        c = S.cell(row=r, column=j, value=h)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
    for p in res.profile_rows:
        r += 1
        sub = res.peers[res.peers["pg"] == p["pg"]]
        for j, v in enumerate([p["pg"], p["aval"], p["lines"], p["vol"], int((sub["tier"] == 1).sum()),
                               int((sub["tier"] == 2).sum())], 1):
            c = S.cell(row=r, column=j, value=_v(v))
            c.font, c.border = F_B, BOX
        S.cell(row=r, column=4).number_format = INT
    r += 2
    S.cell(row=r, column=1, value="Offer Value at Recommended Price Points").font = F_BOLD
    r += 1
    for j, h in enumerate(["Price Point", "Basis", "12M Revenue", "Est. Margin %", "Disc. off List"], 1):
        c = S.cell(row=r, column=j, value=h)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
    rn = "'Price Recommendations'!"
    pts = [("Floor", f"P{cfg.p_floor:g} of similarity-weighted peer prices"),
           ("Typical", f"P{cfg.p_typical:g} (weighted median) of peer prices"),
           ("Target", f"P{cfg.p_target:g} of similarity-weighted peer prices"),
           ("Proposed", "Proposed Price column (editable)")]
    for lab, basis in pts:
        r += 1
        S.cell(row=r, column=1, value=lab)
        S.cell(row=r, column=2, value=basis)
        S.cell(row=r, column=3, value=f"={rn}{ci['Revenue @ ' + lab]}{tot}").number_format = '#,##0;(#,##0);"-"'
        S.cell(row=r, column=4, value=f"={rn}{ci['Margin % @ ' + lab]}{tot}").number_format = PCT
        S.cell(row=r, column=5, value=f"={rn}{ci['Disc. off List @ ' + lab]}{tot}").number_format = PCT
        for j in range(1, 6):
            S.cell(row=r, column=j).border = BOX
            S.cell(row=r, column=j).font = F_LINK if j > 2 else F_B
    r += 1
    S.cell(row=r, column=1, value="Current prices x expected volume (where history exists)").font = F_B
    S.cell(row=r, column=3, value=f"=SUMPRODUCT({rn}{ci['Expected 12M Qty']}{first}:{ci['Expected 12M Qty']}{last},"
                                  f"{rn}{ci['Current Net ASP (customer history)']}{first}:{ci['Current Net ASP (customer history)']}{last})"
            ).number_format = '#,##0;(#,##0);"-"'
    S.cell(row=r, column=3).font = F_LINK
    r += 1
    S.cell(row=r, column=1, value="Offer value at list price (expected volume x list unit price)").font = F_B
    S.cell(row=r, column=3, value=f"={rn}{ci['Expected 12M List Value']}{tot}").number_format = '#,##0;(#,##0);"-"'
    S.cell(row=r, column=3).font = F_LINK
    r += 2
    S.cell(row=r, column=1, value="Recommendation Confidence").font = F_BOLD
    r += 1
    for j, h in enumerate(["Confidence", "Meaning", "Offer Lines"], 1):
        c = S.cell(row=r, column=j, value=h)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
    meanings = {"High": f">= {cfg.min_peers} close peers (score >= {cfg.close_threshold:g})",
                "Medium": f">= {cfg.min_peers} broad peers (score >= {cfg.broad_threshold:g})",
                "Low": "Market-wide range (insufficient close/broad peers)",
                "Very Low": f"Fewer than {cfg.min_peers} buyers in the whole market",
                "None": "No peer purchases - manual pricing required"}
    for k, m in meanings.items():
        r += 1
        S.cell(row=r, column=1, value=k)
        S.cell(row=r, column=2, value=m)
        S.cell(row=r, column=3, value=f'=COUNTIF({rn}{ci["Confidence"]}{first}:{ci["Confidence"]}{last},A{r})')
        for j in range(1, 4):
            S.cell(row=r, column=j).border = BOX
            S.cell(row=r, column=j).font = F_B
    r += 1
    S.cell(row=r, column=1, value="Lines with proposed price below Floor").font = F_B
    S.cell(row=r, column=3, value=f'=COUNTIF({rn}{ci["Price Position"]}{first}:{ci["Price Position"]}{last},"Below Floor")').font = F_BOLD

    # ---------------- Peer Group ----------------
    Pp = ws_p
    Pp["A1"] = "Peer Group - customer similarity scores by Product Group"
    Pp["A1"].font = F_TITLE
    Pp["A2"] = (f"Showing customers with score >= {cfg.broad_threshold:g}. Score = weighted sum of Volume, Customer Type, "
                f"GPO and Avalanche similarity (0-100). Volume = 12M revenue at list price; "
                f"Volume ratio = peer list value / offer list value.")
    Pp["A2"].font = Font(name=FONT, size=9, italic=True)
    ph = ["Product Group", "Peer Customer", "Customer Type", "GPO / Buying Grp 1", "IDN Parent / Buying Grp 2",
          "Avalanche Segment", "12M List Value (" + ("product group" if cfg.volume_scope == "group" else "all groups") + ")", "Volume Ratio",
          "Volume Sim.", "Cust Type Sim.", "GPO Sim.", "Avalanche Sim.", "Similarity Score", "Peer Tier"]
    _header(Pp, 4, ph, [12, 42, 13, 34, 34, 11, 14, 9, 9, 9, 9, 9, 10, 18])
    pv = res.peers[res.peers["score"] >= cfg.broad_threshold].sort_values(["pg", "score", "vol"], ascending=[True, False, False])
    tn = {1: "Tier 1 - Close", 2: "Tier 2 - Broad", 3: "Tier 3"}
    for i, p in enumerate(pv.itertuples(index=False), 5):
        vals = [p.pg, p.customer, p.cust_type, p.gpo, p.idn, p.aval, p.vol, p.vol_ratio, p.s_vol, p.s_type,
                p.s_gpo, p.s_aval, p.score, tn[p.tier]]
        for j, v in enumerate(vals, 1):
            c = Pp.cell(row=i, column=j, value=_v(v))
            c.font, c.border = F_B, BOX
        Pp.cell(row=i, column=7).number_format = INT
        Pp.cell(row=i, column=8).number_format = '0.00"x"'
        for j in (9, 10, 11, 12):
            Pp.cell(row=i, column=j).number_format = "0%"
        Pp.cell(row=i, column=13).number_format = "0.0"
    Pp.freeze_panes = "C5"
    if len(pv):
        Pp.auto_filter.ref = f"A4:N{4 + len(pv)}"
    _landscape(Pp)

    # ---------------- Peer Price Detail ----------------
    D = ws_d
    D["A1"] = "Peer Price Detail - peer transactions used for each offer line"
    D["A1"].font = F_TITLE
    dh = ["Offer Line", "L5 Product Brand", "Material Group", "Peer Customer", "Similarity Score", "Peer Tier",
          "Peer 12M Qty", "Peer Net ASP", "Qty Proximity", "Weight", "Weight Share"]
    _header(D, 3, dh, [8, 48, 16, 42, 10, 9, 10, 12, 10, 10, 10])
    if len(res.detail):
        dd = res.detail.sort_values(["line", "weight"], ascending=[True, False]).reset_index(drop=True)
        n0, n1 = 4, 3 + len(dd)
        for i, d in enumerate(dd.itertuples(index=False), n0):
            for j, v in enumerate([d.line, d.l5, d.mg, d.customer, d.score, d.tier, d.qty, d.asp, d.qty_prox, d.weight], 1):
                c = D.cell(row=i, column=j, value=_v(v))
                c.font = F_B
            D.cell(row=i, column=11, value=f"=J{i}/SUMIF($A${n0}:$A${n1},A{i},$J${n0}:$J${n1})").font = F_B
            D.cell(row=i, column=7).number_format = INT
            D.cell(row=i, column=8).number_format = NUM
            D.cell(row=i, column=9).number_format = "0.00"
            D.cell(row=i, column=10).number_format = "0.0"
            D.cell(row=i, column=11).number_format = PCT
            D.cell(row=i, column=5).number_format = "0.0"
        D.auto_filter.ref = f"A3:K{n1}"
    D.freeze_panes = "A4"
    _landscape(D)

    # ---------------- Method & Data Quality ----------------
    M = ws_m
    M.column_dimensions["A"].width = 48
    M.column_dimensions["B"].width = 100
    M["A1"] = "Methodology, Parameters & Data Quality"
    M["A1"].font = F_TITLE
    method = [
        ("1. Data preparation", "Sales history is aggregated to Customer x L5 Product Brand x Material Group (net qty, net sales, "
         "std COGS, list price value). Combinations with zero/negative net qty or net sales (returns, credits, free goods) "
         "are excluded from pricing. Net ASP = Net Total / Qty."),
        ("2. Outliers", f"Per component, customer prices outside a {cfg.outlier_iqr:g} x IQR fence on log(price) are excluded "
         "(only where >= 8 customers buy the component)."),
        ("3. Customer volume (list value)", "Volume is measured as 12-month revenue value at list price ('List Price Total Value'), "
         "so customers can be compared across products with very different unit prices, independent of the discounts "
         "they already receive. Peers: total list value from the history, net of returns/credits. "
         "Offer customer: expected 12M units x unit list price, taken from the offer file if provided, otherwise "
         "the customer's own historical list price per unit for the component, otherwise the market average "
         "(see 'List Price Source'). Scope: " + ("within the Product Group." if cfg.volume_scope == "group" else
         "all Product Groups (offer list value plus historical list value of groups not in the offer).")),
        ("4. Offer customer profile", "Customer Type, GPO, IDN from the offer file (history used if blank). Avalanche segment per "
         "Product Group from the offer file (history used if blank)."),
        ("5. Peer similarity score (0-100)", f"Volume {cfg.w_volume:g} | Customer Type {cfg.w_cust_type:g} | GPO {cfg.w_gpo:g} | "
         f"Avalanche {cfg.w_avalanche:g} (re-weighted if a dimension is unknown for the offer customer). "
         f"Volume similarity = 1 - |ln(peer list value / offer list value)| / ln({cfg.volume_band:g}), floored at 0 "
         f"(1.0 = same list value, 0 at {cfg.volume_band:g}x apart). "
         f"GPO: same GPO = 1, different GPO but same IDN parent = {cfg.idn_partial:g}; customers without GPO match each other. "
         f"Avalanche: same tier = 1, adjacent tier = {cfg.adjacent_aval:g}. Peer avalanche = segment with most net sales in that Product Group."),
        ("6. Peer tiers", f"Tier 1 close peers: score >= {cfg.close_threshold:g}. Tier 2 broad peers: score >= {cfg.broad_threshold:g}. "
         f"Tier 3: all customers buying the component. For each offer line the tightest tier with >= {cfg.min_peers} buying peers is used. "
         "The offer customer itself is always excluded from its peer set."),
        ("7. Component match", "Peers must have bought the same L5 Product Brand" + (" and Material Group" if cfg.use_material_group else "") +
         (". If fewer than the minimum peers, all material groups of the L5 are pooled." if cfg.use_material_group else ".")),
        ("8. Price points", f"Similarity-weighted percentiles of peer net ASPs: Floor = P{cfg.p_floor:g}, Typical = P{cfg.p_typical:g}, "
         f"Target = P{cfg.p_target:g}. Weight = similarity score" + (
             f" x component-quantity proximity, exp(-0.5 x (ln(peer qty / offer qty) / ln({cfg.qty_band:g}))^2), floored at "
             f"{cfg.min_qty_weight:g}, so peers buying similar quantities of the specific component carry most weight "
             "(captures volume-tier pricing). Units are used here because, within a single component, list value is "
             "proportional to units."
             if cfg.weight_by_qty else ".") + " Discount off list = 1 - price / list unit price."),
        ("9. Quantity guidance", "Offer line quantity is ranked against the peers' quantities for that component: >= 75th percentile "
         "suggests pricing between Typical and Floor is justifiable; <= 25th percentile suggests holding Typical-to-Target."),
        ("10. Cost & margin", "Est. Std Unit Cost = total standard COGS / total units for the component across the market history; "
         "margin % = 1 - unit cost / price. Floor prices below unit cost are flagged."),
        ("Interpretation", "Floor = lowest price that remains defensible against comparable customers (walk-away guide). "
         "Typical = what comparable customers usually pay. Target = aspirational opening position. "
         "Ranges are descriptive of historical peer pricing and should be reviewed with commercial and contracting policies."),
    ]
    r = 3
    for k, v in method:
        M.cell(row=r, column=1, value=k).font = F_BOLD
        c = M.cell(row=r, column=2, value=v)
        c.font, c.alignment = F_B, Alignment(wrap_text=True, vertical="top")
        M.cell(row=r, column=1).alignment = Alignment(vertical="top")
        r += 1
    r += 1
    M.cell(row=r, column=1, value="Data quality").font = F_BOLD
    for k, v in res.dq:
        r += 1
        M.cell(row=r, column=1, value=k).font = F_B
        M.cell(row=r, column=2, value=_v(v)).font = F_B
        M.cell(row=r, column=2).alignment = Alignment(horizontal="left")
    r += 2
    M.cell(row=r, column=1, value="Parameters used").font = F_BOLD
    for k, v in vars(cfg).items():
        r += 1
        M.cell(row=r, column=1, value=k).font = F_B
        M.cell(row=r, column=2, value=str(v)).font = F_IN
        M.cell(row=r, column=2).alignment = Alignment(horizontal="left")

    for ws in wb.worksheets:
        _landscape(ws)
        ws.sheet_view.showGridLines = ws.title not in ("Summary", "Method & Data Quality")
    wb.save(out_path)


# ----------------------------------------------------------------------------------
# CLI / GUI entry point
# ----------------------------------------------------------------------------------
def pick_files():
    import tkinter as tk
    from tkinter import filedialog, messagebox
    root = tk.Tk()
    root.withdraw()
    ft = [("Excel files", "*.xlsx *.xlsm *.xls")]
    h = filedialog.askopenfilename(title="Select SALES HISTORY Excel file", filetypes=ft)
    if not h:
        sys.exit("No sales history file selected.")
    o = filedialog.askopenfilename(title="Select OFFER Excel file", filetypes=ft, initialdir=os.path.dirname(h))
    if not o:
        sys.exit("No offer file selected.")
    out = filedialog.asksaveasfilename(title="Save analysis as", defaultextension=".xlsx", filetypes=ft,
                                       initialdir=os.path.dirname(o),
                                       initialfile=f"Peer_Pricing_Analysis_{datetime.now():%Y%m%d}.xlsx")
    return h, o, out or None, (root, messagebox)


def main(argv=None):
    d = Config()
    ap = argparse.ArgumentParser(description="Peer-matched offer pricing analysis (Floor / Typical / Target).")
    ap.add_argument("history", nargs="?", help="Sales history Excel file")
    ap.add_argument("offer", nargs="?", help="Offer Excel file")
    ap.add_argument("-o", "--output", help="Output Excel file")
    ap.add_argument("--w-volume", type=float, default=d.w_volume, help="Similarity weight: list-value volume (default %(default)s)")
    ap.add_argument("--w-cust-type", type=float, default=d.w_cust_type, help="Similarity weight: customer type (default %(default)s)")
    ap.add_argument("--w-gpo", type=float, default=d.w_gpo, help="Similarity weight: GPO / buying group (default %(default)s)")
    ap.add_argument("--w-avalanche", type=float, default=d.w_avalanche, help="Similarity weight: avalanche segment (default %(default)s)")
    ap.add_argument("--volume-scope", choices=["group", "total"], default=d.volume_scope, help="Compare list value within the product group or across all groups (default %(default)s)")
    ap.add_argument("--volume-band", type=float, default=d.volume_band, help="List-value ratio at which volume similarity reaches 0 (default %(default)s)")
    ap.add_argument("--close-threshold", type=float, default=d.close_threshold, help="Min score for Tier 1 close peers (default %(default)s)")
    ap.add_argument("--broad-threshold", type=float, default=d.broad_threshold, help="Min score for Tier 2 broad peers (default %(default)s)")
    ap.add_argument("--min-peers", type=int, default=d.min_peers, help="Min buying peers needed to use a tier (default %(default)s)")
    ap.add_argument("--p-floor", type=float, default=d.p_floor, help="Percentile for Floor price (default %(default)s)")
    ap.add_argument("--p-typical", type=float, default=d.p_typical, help="Percentile for Typical price (default %(default)s)")
    ap.add_argument("--p-target", type=float, default=d.p_target, help="Percentile for Target price (default %(default)s)")
    ap.add_argument("--outlier-iqr", type=float, default=d.outlier_iqr, help="IQR multiplier for log-price outlier removal, 0 = off (default %(default)s)")
    ap.add_argument("--qty-band", type=float, default=d.qty_band, help="Component quantity ratio controlling peer price weighting (default %(default)s)")
    ap.add_argument("--no-qty-weighting", action="store_true", help="Weight peer prices by similarity score only")
    ap.add_argument("--l5-only", action="store_true", help="Match on L5 only (ignore Material Group)")
    a = ap.parse_args(argv)

    gui = None
    if not (a.history and a.offer):
        a.history, a.offer, out, gui = pick_files()
        a.output = a.output or out
    if not (a.p_floor <= a.p_typical <= a.p_target):
        sys.exit("Percentiles must satisfy floor <= typical <= target.")
    cfg = Config(w_volume=a.w_volume, w_cust_type=a.w_cust_type, w_gpo=a.w_gpo, w_avalanche=a.w_avalanche,
                 volume_scope=a.volume_scope, volume_band=a.volume_band, qty_band=a.qty_band,
                 close_threshold=a.close_threshold, broad_threshold=a.broad_threshold, min_peers=a.min_peers,
                 p_floor=a.p_floor, p_typical=a.p_typical, p_target=a.p_target, outlier_iqr=a.outlier_iqr,
                 weight_by_qty=not a.no_qty_weighting, use_material_group=not a.l5_only)
    out = a.output or os.path.join(os.path.dirname(os.path.abspath(a.offer)),
                                   f"Peer_Pricing_Analysis_{datetime.now():%Y%m%d_%H%M}.xlsx")
    try:
        res = run_analysis(a.history, a.offer, cfg)
        write_workbook(res, out)
    except (ValueError, KeyError) as e:   # input/data problems: report clearly rather than as a traceback
        if gui:
            gui[1].showerror("Peer Pricing Analysis", str(e))
        sys.exit(f"Error: {e}")
    msg = (f"Analysis complete for {res.target['name']}: {len(res.recs)} offer lines priced.\n"
           f"Confidence: {res.recs['conf'].value_counts().to_dict()}\nOutput: {out}")
    print(msg)
    if gui:
        gui[1].showinfo("Peer Pricing Analysis", msg)


if __name__ == "__main__":
    main()
