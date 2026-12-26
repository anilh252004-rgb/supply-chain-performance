"""Build the English Supply Chain Performance Report (Word), charts, and verified figures.

Re-runnable script:
    python report/build_report.py

Reads:
    data/supply_chain_data.csv

Writes:
    report/verified_figures.json
    report/charts/01_fail_rate_by_supplier.png
    report/charts/02_defect_rate_by_lead_time.png
    report/charts/03_low_stock_by_action.png
    report/charts/04_shipping_days_by_mode.png
    report/Supply_Chain_Performance_Report.docx
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

# Use non-interactive backend before importing pyplot
os.environ["MPLBACKEND"] = "Agg"

import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Mm, Pt, RGBColor


# ---------------------------------------------------------------------------
# Paths and visual palette (matches the companion Power BI theme)
# ---------------------------------------------------------------------------
REPORT_DIR = Path(__file__).resolve().parent
PROJECT_DIR = REPORT_DIR.parent
DATA_PATH = PROJECT_DIR / "data" / "supply_chain_data.csv"
CHARTS_DIR = REPORT_DIR / "charts"
JSON_PATH = REPORT_DIR / "verified_figures.json"
DOCX_PATH = REPORT_DIR / "Supply_Chain_Performance_Report.docx"

TEAL_HEX = "#0F6E73"
TEAL_LIGHT_HEX = "#E9F2F2"
ALERT_HEX = "#D03B3B"
TEXT_HEX = "#1F2A30"
MUTED_HEX = "#52636B"
BORDER_HEX = "#D3DFE2"
ROW_ALT_HEX = "#F5F8F8"

TEAL_RGB = RGBColor(0x0F, 0x6E, 0x73)
ALERT_RGB = RGBColor(0xD0, 0x3B, 0x3B)
TEXT_RGB = RGBColor(0x1F, 0x2A, 0x30)
MUTED_RGB = RGBColor(0x52, 0x63, 0x6B)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

# Pre-computed permutation test p-values quoted as given by the project brief
PERMUTATION_TESTS_QUOTED = {
    "distinguishable_from_chance": {
        "fail_rate_by_supplier_p": 0.003,
        "defect_rate_gt10_vs_le10_days_p": 0.002,
        "shipping_time_by_mode_p": 0.005,
    },
    "not_distinguishable_from_chance": {
        "avg_defect_rate_by_supplier_p": 0.35,
        "transport_cost_by_mode_p": 0.27,
        "transport_cost_by_route_p": 0.14,
    },
    "note": "Pre-computed permutation test p-values quoted as given.",
}


# ---------------------------------------------------------------------------
# 1. Data loading, cleaning, metric computation, and strict assertions
# ---------------------------------------------------------------------------
def load_and_prepare_data(csv_path: Path) -> tuple[pd.DataFrame, int]:
    df = pd.read_csv(csv_path)
    raw_col_count = int(df.shape[1])
    df["Product_Type_Clean"] = df["Product type"].str.strip().str.title()

    def assign_band(days: float) -> str:
        if days <= 10:
            return "1-10 days"
        if days <= 20:
            return "11-20 days"
        return "21-30 days"

    def assign_stock_action(row: pd.Series) -> str:
        if row["Stock levels"] >= 20:
            return "Stock OK"
        status = row["Inspection results"]
        if status == "Pass":
            return "Reorder now"
        if status == "Pending":
            return "Inspect first"
        return "Fix quality first"

    df["Lead_Time_Band"] = df["Lead time"].apply(assign_band)
    df["Stock_Action"] = df.apply(assign_stock_action, axis=1)
    return df, raw_col_count


def compute_metrics(df: pd.DataFrame, raw_col_count: int) -> dict[str, Any]:
    total_revenue = float(df["Revenue generated"].sum())
    total_units = int(df["Number of products sold"].sum())
    total_transport_cost = float(df["Costs"].sum())
    transport_cost_pct_rev = total_transport_cost / total_revenue * 100.0
    avg_supplier_lt = float(df["Lead time"].mean())
    avg_defect_rate = float(df["Defect rates"].mean())
    avg_shipping_time = float(df["Shipping times"].mean())

    insp_counts = df["Inspection results"].value_counts().to_dict()
    pass_count = int(insp_counts.get("Pass", 0))
    fail_count = int(insp_counts.get("Fail", 0))
    pending_count = int(insp_counts.get("Pending", 0))
    inspected_count = pass_count + fail_count
    overall_fail_rate = fail_count / inspected_count * 100.0

    # Revenue vs Price * Units check (> 5% relative difference)
    calc_rev = df["Price"] * df["Number of products sold"]
    rel_diff = (calc_rev - df["Revenue generated"]).abs() / df["Revenue generated"]
    rev_mismatch_gt_5pct = int((rel_diff > 0.05).sum())

    # Supplier breakdown
    suppliers = []
    for sup_name, grp in df.groupby("Supplier name", sort=True):
        insp_g = grp[grp["Inspection results"].isin(["Pass", "Fail"])]
        s_pass = int((insp_g["Inspection results"] == "Pass").sum())
        s_fail = int((insp_g["Inspection results"] == "Fail").sum())
        s_pending = int((grp["Inspection results"] == "Pending").sum())
        s_insp = s_pass + s_fail
        s_fail_rate = (s_fail / s_insp * 100.0) if s_insp > 0 else None
        s_rev = float(grp["Revenue generated"].sum())
        suppliers.append(
            {
                "supplier": sup_name,
                "sku_count": int(len(grp)),
                "pass_count": s_pass,
                "fail_count": s_fail,
                "pending_count": s_pending,
                "inspected_count": s_insp,
                "fail_rate_pct": round(s_fail_rate, 1) if s_fail_rate is not None else None,
                "fail_rate_exact_pct": s_fail_rate,
                "revenue": round(s_rev, 2),
                "revenue_rounded": int(round(s_rev)),
                "revenue_share_pct": round(s_rev / total_revenue * 100.0, 1),
                "avg_defect_rate_pct": round(float(grp["Defect rates"].mean()), 2),
                "avg_supplier_lead_time_days": round(float(grp["Lead time"].mean()), 1),
                "low_stock_skus": int((grp["Stock levels"] < 20).sum()),
            }
        )

    # Lead time bands
    band_order = ["1-10 days", "11-20 days", "21-30 days"]
    lead_time_bands = []
    for band in band_order:
        grp = df[df["Lead_Time_Band"] == band]
        lead_time_bands.append(
            {
                "band": band,
                "sku_count": int(len(grp)),
                "avg_defect_rate_pct": round(float(grp["Defect rates"].mean()), 2),
                "avg_defect_rate_exact_pct": float(grp["Defect rates"].mean()),
            }
        )

    lt_defect_corr = float(df["Lead time"].corr(df["Defect rates"]))
    le10_df = df[df["Lead time"] <= 10]
    gt10_df = df[df["Lead time"] > 10]

    # Low stock (< 20 units)
    low_df = df[df["Stock levels"] < 20].copy()
    low_stock_rev = float(low_df["Revenue generated"].sum())
    low_stock_rev_pct = low_stock_rev / total_revenue * 100.0

    action_order = ["Reorder now", "Inspect first", "Fix quality first"]
    low_stock_actions = []
    for act in action_order:
        grp = low_df[low_df["Stock_Action"] == act]
        a_rev = float(grp["Revenue generated"].sum())
        low_stock_actions.append(
            {
                "action": act,
                "inspection_status": {
                    "Reorder now": "Pass",
                    "Inspect first": "Pending",
                    "Fix quality first": "Fail",
                }[act],
                "sku_count": int(len(grp)),
                "revenue": round(a_rev, 2),
                "revenue_rounded": int(round(a_rev)),
                "revenue_share_total_pct": round(a_rev / total_revenue * 100.0, 1),
            }
        )

    zero_stock_df = df[df["Stock levels"] == 0]
    zero_stock_skus = [
        {
            "sku": row["SKU"],
            "product_type": row["Product_Type_Clean"],
            "supplier": row["Supplier name"],
            "inspection_result": row["Inspection results"],
            "stock_level": int(row["Stock levels"]),
            "revenue_rounded": int(round(float(row["Revenue generated"]))),
            "action": row["Stock_Action"],
        }
        for _, row in zero_stock_df.iterrows()
    ]

    # Full list of 27 low-stock SKUs sorted by Action priority, then stock ascending, then revenue descending
    action_rank = {"Fix quality first": 1, "Inspect first": 2, "Reorder now": 3}
    low_df["action_rank"] = low_df["Stock_Action"].map(action_rank)
    low_df_sorted = low_df.sort_values(
        by=["action_rank", "Stock levels", "Revenue generated"],
        ascending=[True, True, False],
    )
    low_stock_sku_list = [
        {
            "sku": row["SKU"],
            "product_type": row["Product_Type_Clean"],
            "supplier": row["Supplier name"],
            "stock_level": int(row["Stock levels"]),
            "inspection_result": row["Inspection results"],
            "defect_rate_pct": round(float(row["Defect rates"]), 2),
            "supplier_lead_time_days": int(row["Lead time"]),
            "revenue_rounded": int(round(float(row["Revenue generated"]))),
            "action": row["Stock_Action"],
        }
        for _, row in low_df_sorted.iterrows()
    ]

    # Transport modes
    modes = []
    for mode_name, grp in df.groupby("Transportation modes", sort=True):
        m_cost = float(grp["Costs"].sum())
        modes.append(
            {
                "mode": mode_name,
                "sku_count": int(len(grp)),
                "avg_shipping_days": round(float(grp["Shipping times"].mean()), 1),
                "avg_shipping_days_exact": float(grp["Shipping times"].mean()),
                "avg_transport_cost_per_sku": int(round(float(grp["Costs"].mean()))),
                "avg_transport_cost_exact": round(float(grp["Costs"].mean()), 2),
                "total_transport_cost": int(round(m_cost)),
            }
        )
    modes.sort(key=lambda x: x["avg_shipping_days_exact"])

    # Routes
    routes = []
    for route_name, grp in df.groupby("Routes", sort=True):
        routes.append(
            {
                "route": route_name,
                "sku_count": int(len(grp)),
                "avg_transport_cost_per_sku": int(round(float(grp["Costs"].mean()))),
                "avg_transport_cost_exact": round(float(grp["Costs"].mean()), 2),
                "avg_shipping_days": round(float(grp["Shipping times"].mean()), 1),
            }
        )

    # Product types
    product_types = []
    for pt_name, grp in df.groupby("Product_Type_Clean", sort=True):
        p_rev = float(grp["Revenue generated"].sum())
        product_types.append(
            {
                "product_type": pt_name,
                "sku_count": int(len(grp)),
                "revenue_rounded": int(round(p_rev)),
                "revenue_share_pct": round(p_rev / total_revenue * 100.0, 1),
                "avg_defect_rate_pct": round(float(grp["Defect rates"].mean()), 2),
            }
        )

    metrics = {
        "dataset": {
            "source_file": "data/supply_chain_data.csv",
            "row_count": int(df.shape[0]),
            "column_count": raw_col_count,
            "missing_values": int(df.isna().sum().sum()),
            "duplicate_skus": int(df["SKU"].duplicated().sum()),
            "revenue_not_equal_price_x_units_gt_5pct_count": rev_mismatch_gt_5pct,
        },
        "overview": {
            "total_revenue": round(total_revenue, 2),
            "total_revenue_rounded": int(round(total_revenue)),
            "total_units_sold": total_units,
            "total_transport_cost": round(total_transport_cost, 2),
            "total_transport_cost_rounded": int(round(total_transport_cost)),
            "transport_cost_pct_revenue": round(transport_cost_pct_rev, 1),
            "avg_supplier_lead_time_days": round(avg_supplier_lt, 1),
            "avg_defect_rate_pct": round(avg_defect_rate, 2),
            "avg_shipping_time_days": round(avg_shipping_time, 1),
            "inspection_pass": pass_count,
            "inspection_fail": fail_count,
            "inspection_pending": pending_count,
            "inspection_completed": inspected_count,
            "overall_fail_rate_pct": round(overall_fail_rate, 1),
        },
        "suppliers": suppliers,
        "lead_time_and_defects": {
            "bands": lead_time_bands,
            "pearson_r": round(lt_defect_corr, 2),
            "pearson_r_exact": round(lt_defect_corr, 4),
            "le_10_days_sku_count": int(len(le10_df)),
            "le_10_days_avg_defect_pct": round(float(le10_df["Defect rates"].mean()), 2),
            "gt_10_days_sku_count": int(len(gt10_df)),
            "gt_10_days_avg_defect_pct": round(float(gt10_df["Defect rates"].mean()), 2),
        },
        "low_stock": {
            "threshold_units_lt": 20,
            "sku_count": int(len(low_df)),
            "revenue": round(low_stock_rev, 2),
            "revenue_rounded": int(round(low_stock_rev)),
            "revenue_share_pct": round(low_stock_rev_pct, 1),
            "by_action": low_stock_actions,
            "zero_stock_skus": zero_stock_skus,
            "skus": low_stock_sku_list,
        },
        "transport": {
            "by_mode": modes,
            "by_route": routes,
        },
        "product_types": product_types,
        "permutation_tests_quoted": PERMUTATION_TESTS_QUOTED,
    }
    return metrics


def verify_reference_figures(m: dict[str, Any]) -> None:
    """Assert every reference figure specified in the project brief."""
    ds = m["dataset"]
    ov = m["overview"]

    assert ds["row_count"] == 100, f"Expected 100 rows, got {ds['row_count']}"
    assert ds["column_count"] == 24, f"Expected 24 columns, got {ds['column_count']}"
    assert ds["missing_values"] == 0, f"Expected 0 nulls, got {ds['missing_values']}"
    assert ds["duplicate_skus"] == 0, f"Expected 0 duplicate SKUs, got {ds['duplicate_skus']}"
    assert ds["revenue_not_equal_price_x_units_gt_5pct_count"] == 97, (
        f"Expected 97 mismatched revenue SKUs, got {ds['revenue_not_equal_price_x_units_gt_5pct_count']}"
    )

    assert ov["total_revenue_rounded"] == 577605
    assert ov["total_units_sold"] == 46099
    assert ov["total_transport_cost_rounded"] == 52925
    assert ov["transport_cost_pct_revenue"] == 9.2
    assert ov["avg_supplier_lead_time_days"] == 17.1
    assert ov["avg_defect_rate_pct"] == 2.28
    assert ov["inspection_pass"] == 23
    assert ov["inspection_fail"] == 36
    assert ov["inspection_pending"] == 41
    assert ov["overall_fail_rate_pct"] == 61.0

    sup_map = {s["supplier"]: s for s in m["suppliers"]}
    expected_sup = {
        "Supplier 1": (6, 19, 31.6),
        "Supplier 2": (8, 13, 61.5),
        "Supplier 3": (3, 5, 60.0),
        "Supplier 4": (12, 12, 100.0),
        "Supplier 5": (7, 10, 70.0),
    }
    for name, (exp_fail, exp_insp, exp_rate) in expected_sup.items():
        s = sup_map[name]
        assert s["fail_count"] == exp_fail, f"{name} fail mismatch: {s['fail_count']}"
        assert s["inspected_count"] == exp_insp, f"{name} insp mismatch: {s['inspected_count']}"
        assert s["fail_rate_pct"] == exp_rate, f"{name} fail rate mismatch: {s['fail_rate_pct']}"
    assert sup_map["Supplier 1"]["revenue_share_pct"] == 27.3

    band_map = {b["band"]: b["avg_defect_rate_pct"] for b in m["lead_time_and_defects"]["bands"]}
    assert band_map["1-10 days"] == 1.57
    assert band_map["11-20 days"] == 2.42
    assert band_map["21-30 days"] == 2.66
    assert m["lead_time_and_defects"]["pearson_r"] == 0.30

    ls = m["low_stock"]
    assert ls["sku_count"] == 27
    assert ls["revenue_share_pct"] == 29.9
    act_map = {a["action"]: (a["sku_count"], a["revenue_rounded"]) for a in ls["by_action"]}
    assert act_map["Reorder now"] == (6, 39335)
    assert act_map["Inspect first"] == (11, 75333)
    assert act_map["Fix quality first"] == (10, 58231)
    assert [z["sku"] for z in ls["zero_stock_skus"]] == ["SKU68"]

    mode_map = {x["mode"]: x for x in m["transport"]["by_mode"]}
    assert mode_map["Road"]["avg_shipping_days"] == 4.7
    assert mode_map["Air"]["avg_shipping_days"] == 5.1
    assert mode_map["Rail"]["avg_shipping_days"] == 6.6
    assert mode_map["Sea"]["avg_shipping_days"] == 7.1

    assert mode_map["Sea"]["avg_transport_cost_per_sku"] == 418
    assert mode_map["Rail"]["avg_transport_cost_per_sku"] == 542
    assert mode_map["Road"]["avg_transport_cost_per_sku"] == 553
    assert mode_map["Air"]["avg_transport_cost_per_sku"] == 562

    route_map = {x["route"]: x for x in m["transport"]["by_route"]}
    assert route_map["Route A"]["avg_transport_cost_per_sku"] == 485
    assert route_map["Route B"]["avg_transport_cost_per_sku"] == 596
    assert route_map["Route C"]["avg_transport_cost_per_sku"] == 500


# ---------------------------------------------------------------------------
# 2. Chart generation (dpi 200, single teal hue + at most one red highlight)
# ---------------------------------------------------------------------------
def configure_matplotlib() -> None:
    plt.rcParams.update(
        {
            "font.family": "sans-serif",
            "font.sans-serif": ["Segoe UI", "Calibri", "DejaVu Sans"],
            "axes.edgecolor": BORDER_HEX,
            "axes.linewidth": 0.8,
            "text.color": TEXT_HEX,
            "axes.labelcolor": TEXT_HEX,
            "xtick.color": MUTED_HEX,
            "ytick.color": TEXT_HEX,
            "figure.facecolor": "#FFFFFF",
            "axes.facecolor": "#FFFFFF",
        }
    )


def style_axes_clean(ax: plt.Axes) -> None:
    ax.grid(False)
    for spine in ["top", "right", "bottom"]:
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color(BORDER_HEX)
    ax.spines["left"].set_linewidth(0.9)
    ax.tick_params(axis="both", length=0)


def add_chart_header(fig: plt.Figure, title: str, subtitle: str) -> None:
    """Place bold finding title at top and muted subtitle directly below it."""
    fig.text(
        0.015,
        0.965,
        title,
        fontsize=10.6,
        fontweight="bold",
        color=TEXT_HEX,
        ha="left",
        va="top",
    )
    fig.text(
        0.015,
        0.885,
        subtitle,
        fontsize=8.2,
        color=MUTED_HEX,
        ha="left",
        va="top",
    )


def build_charts(m: dict[str, Any], charts_dir: Path) -> dict[str, Path]:
    charts_dir.mkdir(parents=True, exist_ok=True)
    configure_matplotlib()
    paths: dict[str, Path] = {}

    # --- Chart 1: Fail rate by supplier ---
    sup_sorted = sorted(
        m["suppliers"],
        key=lambda s: (s["fail_rate_exact_pct"], s["fail_count"]),
        reverse=True,
    )
    labels = [s["supplier"] for s in sup_sorted]
    values = [s["fail_rate_pct"] for s in sup_sorted]
    colors = [ALERT_HEX if s["supplier"] == "Supplier 4" else TEAL_HEX for s in sup_sorted]

    fig, ax = plt.subplots(figsize=(6.8, 3.35), dpi=200)
    y_pos = list(range(len(labels)))
    bars = ax.barh(y_pos, values, height=0.58, color=colors)
    ax.invert_yaxis()
    style_axes_clean(ax)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=9.5, fontweight="semibold")
    ax.set_xticks([])
    ax.set_xlim(0, 128)

    overall_fr = m["overview"]["overall_fail_rate_pct"]
    ax.axvline(overall_fr, color=MUTED_HEX, linestyle="--", linewidth=1.0, zorder=1)
    ax.text(
        overall_fr + 1.2,
        len(labels) - 0.52,
        f"Overall avg: {overall_fr:.1f}%",
        fontsize=8.3,
        color=MUTED_HEX,
        va="bottom",
    )

    for bar, s in zip(bars, sup_sorted):
        w = bar.get_width()
        txt_color = ALERT_HEX if s["supplier"] == "Supplier 4" else TEXT_HEX
        weight = "bold" if s["supplier"] == "Supplier 4" else "semibold"
        ax.text(
            w + 2.0,
            bar.get_y() + bar.get_height() / 2.0,
            f"{s['fail_rate_pct']:.1f}% ({s['fail_count']} of {s['inspected_count']})",
            va="center",
            ha="left",
            fontsize=9.2,
            fontweight=weight,
            color=txt_color,
        )

    add_chart_header(
        fig,
        "Supplier 4 failed every inspected SKU, while Supplier 1 had the lowest fail rate",
        "Inspection fail rate by supplier = Fail / (Fail + Pass); 41 pending SKUs excluded (permutation test p = 0.003)",
    )
    plt.tight_layout(rect=[0, 0, 1, 0.83])
    p1 = charts_dir / "01_fail_rate_by_supplier.png"
    fig.savefig(p1, dpi=200, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    paths["fail_rate_by_supplier"] = p1

    # --- Chart 2: Defect rate by lead time band ---
    bands = m["lead_time_and_defects"]["bands"]
    b_labels = [b["band"] for b in bands]
    b_vals = [b["avg_defect_rate_pct"] for b in bands]
    b_counts = [b["sku_count"] for b in bands]
    b_colors = [TEAL_HEX, TEAL_HEX, ALERT_HEX]

    fig, ax = plt.subplots(figsize=(6.4, 3.25), dpi=200)
    x_pos = list(range(len(b_labels)))
    bars = ax.bar(x_pos, b_vals, width=0.52, color=b_colors)
    ax.grid(False)
    for spine in ["top", "right", "left"]:
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color(BORDER_HEX)
    ax.spines["bottom"].set_linewidth(0.9)
    ax.tick_params(axis="both", length=0)
    ax.set_xticks(x_pos)
    ax.set_xticklabels(
        [f"{lbl}\n(n = {n} SKUs)" for lbl, n in zip(b_labels, b_counts)],
        fontsize=9.3,
        color=TEXT_HEX,
    )
    ax.set_yticks([])
    ax.set_ylim(0, 3.35)

    overall_def = m["overview"]["avg_defect_rate_pct"]
    ax.axhline(overall_def, color=MUTED_HEX, linestyle="--", linewidth=1.0, zorder=1)
    ax.text(
        -0.42,
        overall_def + 0.08,
        f"Portfolio avg: {overall_def:.2f}%",
        fontsize=8.2,
        color=MUTED_HEX,
        ha="left",
    )

    for idx, (bar, val) in enumerate(zip(bars, b_vals)):
        txt_color = ALERT_HEX if idx == 2 else TEXT_HEX
        ax.text(
            bar.get_x() + bar.get_width() / 2.0,
            val + 0.09,
            f"{val:.2f}%",
            ha="center",
            va="bottom",
            fontsize=10.2,
            fontweight="bold",
            color=txt_color,
        )

    add_chart_header(
        fig,
        "Longer supplier lead times are associated with higher average defect rates",
        "Simple average SKU defect rate by lead time band (r = 0.30; >10 days vs <=10 days p = 0.002)",
    )
    plt.tight_layout(rect=[0, 0, 1, 0.83])
    p2 = charts_dir / "02_defect_rate_by_lead_time.png"
    fig.savefig(p2, dpi=200, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    paths["defect_rate_by_lead_time"] = p2

    # --- Chart 3: Low-stock SKUs by action ---
    actions_sorted = sorted(
        m["low_stock"]["by_action"],
        key=lambda a: a["sku_count"],
        reverse=True,
    )
    a_labels = [f"{a['action']}\n({a['inspection_status']})" for a in actions_sorted]
    a_counts = [a["sku_count"] for a in actions_sorted]
    a_colors = [ALERT_HEX if a["action"] == "Fix quality first" else TEAL_HEX for a in actions_sorted]

    fig, ax = plt.subplots(figsize=(6.8, 3.05), dpi=200)
    y_pos = list(range(len(a_labels)))
    bars = ax.barh(y_pos, a_counts, height=0.56, color=a_colors)
    ax.invert_yaxis()
    style_axes_clean(ax)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(a_labels, fontsize=9.3, fontweight="semibold")
    ax.set_xticks([])
    ax.set_xlim(0, 18.8)

    for bar, a in zip(bars, actions_sorted):
        w = bar.get_width()
        is_alert = a["action"] == "Fix quality first"
        extra = " (incl. SKU68 at 0 stock)" if is_alert else ""
        ax.text(
            w + 0.32,
            bar.get_y() + bar.get_height() / 2.0,
            f"{a['sku_count']} SKUs  |  {a['revenue_rounded']:,} currency units{extra}",
            va="center",
            ha="left",
            fontsize=8.9,
            fontweight="bold" if is_alert else "semibold",
            color=ALERT_HEX if is_alert else TEXT_HEX,
        )

    add_chart_header(
        fig,
        "Most low-stock SKUs require inspection or quality fixes before reordering",
        f"27 SKUs with stock < 20 units ({m['low_stock']['revenue_rounded']:,} currency units, {m['low_stock']['revenue_share_pct']:.1f}% of revenue)",
    )
    plt.tight_layout(rect=[0, 0, 1, 0.81])
    p3 = charts_dir / "03_low_stock_by_action.png"
    fig.savefig(p3, dpi=200, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    paths["low_stock_by_action"] = p3

    # --- Chart 4: Shipping days by mode ---
    modes_sorted = m["transport"]["by_mode"]  # already sorted fastest to slowest
    m_labels = [x["mode"] for x in modes_sorted]
    m_days = [x["avg_shipping_days"] for x in modes_sorted]
    m_colors = [TEAL_HEX for _ in modes_sorted]

    fig, ax = plt.subplots(figsize=(6.6, 3.05), dpi=200)
    y_pos = list(range(len(m_labels)))
    bars = ax.barh(y_pos, m_days, height=0.56, color=m_colors)
    ax.invert_yaxis()
    style_axes_clean(ax)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(m_labels, fontsize=9.5, fontweight="semibold")
    ax.set_xticks([])
    ax.set_xlim(0, 10.2)

    for bar, x in zip(bars, modes_sorted):
        w = bar.get_width()
        ax.text(
            w + 0.16,
            bar.get_y() + bar.get_height() / 2.0,
            f"{x['avg_shipping_days']:.1f} days (n = {x['sku_count']} SKUs; avg cost {x['avg_transport_cost_per_sku']:,})",
            va="center",
            ha="left",
            fontsize=8.9,
            fontweight="semibold",
            color=TEXT_HEX,
        )

    add_chart_header(
        fig,
        "Road and Air ship roughly two days faster than Rail and Sea",
        "Average shipping time by transport mode (p = 0.005); avg cost per SKU in currency units shown for reference (p = 0.27)",
    )
    plt.tight_layout(rect=[0, 0, 1, 0.81])
    p4 = charts_dir / "04_shipping_days_by_mode.png"
    fig.savefig(p4, dpi=200, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    paths["shipping_days_by_mode"] = p4

    return paths


# ---------------------------------------------------------------------------
# 3. Word document helpers (python-docx)
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex.lstrip("#")}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=60, bottom=60, left=100, right=100) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_hex: str = BORDER_HEX) -> None:
    color = border_hex.lstrip("#")
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{TEAL_HEX.lstrip("#")}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_row_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_page_number_field(run, field_name: str) -> None:
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_name} "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def configure_document(doc: Document) -> None:
    for section in doc.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.top_margin = Mm(17)
        section.bottom_margin = Mm(17)
        section.left_margin = Mm(18)
        section.right_margin = Mm(18)
        section.footer_distance = Mm(10)

        # Clean footer with title on left and "Page X of Y" on right
        footer = section.footer
        fp = footer.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        fp.paragraph_format.space_before = Pt(0)
        fp.paragraph_format.space_after = Pt(0)

        r_left = fp.add_run("Supply Chain Performance Analysis Report   |   Page ")
        r_left.font.name = "Calibri"
        r_left.font.size = Pt(8.5)
        r_left.font.color.rgb = MUTED_RGB

        r_pg = fp.add_run()
        r_pg.font.name = "Calibri"
        r_pg.font.size = Pt(8.5)
        r_pg.font.color.rgb = MUTED_RGB
        add_page_number_field(r_pg, "PAGE")

        r_of = fp.add_run(" of ")
        r_of.font.name = "Calibri"
        r_of.font.size = Pt(8.5)
        r_of.font.color.rgb = MUTED_RGB

        r_num = fp.add_run()
        r_num.font.name = "Calibri"
        r_num.font.size = Pt(8.5)
        r_num.font.color.rgb = MUTED_RGB
        add_page_number_field(r_num, "NUMPAGES")

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.8)
    normal.font.color.rgb = TEXT_RGB
    normal.paragraph_format.line_spacing = 1.12
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(4.5)

    for level, (size, before, after) in {
        "Heading 1": (13.0, 10, 4),
        "Heading 2": (11.0, 8, 3),
        "Heading 3": (10.2, 6, 2),
    }.items():
        st = doc.styles[level]
        st.font.name = "Calibri"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = TEAL_RGB
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.keep_with_next = True


def add_bottom_border_to_paragraph(paragraph, color_hex: str = TEAL_HEX, size: str = "12") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="{size}" w:space="4" w:color="{color_hex.lstrip("#")}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)


def add_body(doc: Document, text: str, bold_prefix: str | None = None, space_after: float = 4.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.color.rgb = TEXT_RGB
    r1 = p.add_run(text)
    r1.font.color.rgb = TEXT_RGB


def add_bullet(doc: Document, bold_prefix: str, text: str, space_after: float = 2.5) -> None:
    # Items that carry their own "1. " number get a hanging indent instead of a bullet.
    numbered = bold_prefix[:1].isdigit()
    p = doc.add_paragraph(style="Normal" if numbered else "List Bullet")
    if numbered:
        p.paragraph_format.left_indent = Inches(0.25)
        p.paragraph_format.first_line_indent = Inches(-0.18)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.1
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.color.rgb = TEXT_RGB
    r1 = p.add_run(text)
    r1.font.color.rgb = TEXT_RGB


def add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths_mm: list[float],
    right_align_cols: set[int] | None = None,
    font_size: float = 8.8,
    cell_pad_tb: int = 55,
    highlight_rows: set[int] | None = None,
    highlight_cols: set[int] | None = None,
) -> None:
    right_align_cols = right_align_cols or set()
    highlight_rows = highlight_rows or set()
    highlight_cols = highlight_cols if highlight_cols is not None else {0, len(headers) - 1}
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)

    # Header row
    hdr_row = table.rows[0]
    set_row_repeat_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, (h_text, w_mm) in enumerate(zip(headers, col_widths_mm)):
        cell = hdr_row.cells[j]
        cell.width = Mm(w_mm)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, TEAL_HEX)
        set_cell_margins(cell, top=cell_pad_tb + 15, bottom=cell_pad_tb + 15, left=80, right=80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(h_text)
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.font.color.rgb = WHITE_RGB

    # Body rows
    for i, row_vals in enumerate(rows):
        row = table.rows[i + 1]
        set_row_cant_split(row)
        bg = "#FDEFEF" if i in highlight_rows else (ROW_ALT_HEX if i % 2 == 1 else "#FFFFFF")
        for j, (val, w_mm) in enumerate(zip(row_vals, col_widths_mm)):
            cell = row.cells[j]
            cell.width = Mm(w_mm)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=cell_pad_tb, bottom=cell_pad_tb, left=80, right=80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            run = p.add_run(str(val))
            run.font.name = "Calibri"
            run.font.size = Pt(font_size)
            if i in highlight_rows and j in highlight_cols:
                run.bold = True
                run.font.color.rgb = ALERT_RGB
            else:
                run.font.color.rgb = TEXT_RGB

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(3)


def add_chart_with_caption(doc: Document, image_path: Path, caption: str, width_inches: float = 5.95) -> None:
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(3)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(image_path), width=Inches(width_inches))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(5.5)
    r = p_cap.add_run(caption)
    r.italic = True
    r.font.size = Pt(8.5)
    r.font.color.rgb = MUTED_RGB


def add_dashboard_placeholder(doc: Document, token: str, caption: str) -> None:
    """Insert the dashboard screenshot for this token, plus a caption below."""
    names = {
        "[[DASHBOARD_1]]": "1_overview.jpg",
        "[[DASHBOARD_2]]": "2_supplier_quality.jpg",
        "[[DASHBOARD_3]]": "3_inventory_logistics.jpg",
    }
    add_chart_with_caption(doc, Path(__file__).resolve().parents[1] / "docs" / "images" / names[token], caption, 5.6)


# ---------------------------------------------------------------------------
# 4. Build the Word report
# ---------------------------------------------------------------------------
def build_docx_report(m: dict[str, Any], chart_paths: dict[str, Path], out_path: Path) -> None:
    doc = Document()
    configure_document(doc)

    ov = m["overview"]
    sup_map = {s["supplier"]: s for s in m["suppliers"]}
    lt_info = m["lead_time_and_defects"]
    ls = m["low_stock"]
    act_map = {a["action"]: a for a in ls["by_action"]}
    mode_map = {x["mode"]: x for x in m["transport"]["by_mode"]}
    route_map = {x["route"]: x for x in m["transport"]["by_route"]}
    p_sig = m["permutation_tests_quoted"]["distinguishable_from_chance"]
    p_ns = m["permutation_tests_quoted"]["not_distinguishable_from_chance"]

    # -----------------------------------------------------------------------
    # TITLE BLOCK (no separate cover page)
    # -----------------------------------------------------------------------
    p_kicker = doc.add_paragraph()
    p_kicker.paragraph_format.space_before = Pt(0)
    p_kicker.paragraph_format.space_after = Pt(1.5)
    rk = p_kicker.add_run("SUPPLY CHAIN & PROCUREMENT ANALYTICS PROJECT")
    rk.bold = True
    rk.font.size = Pt(8.5)
    rk.font.color.rgb = TEAL_RGB

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(2)
    rt = p_title.add_run("Supply Chain Performance Analysis Report")
    rt.bold = True
    rt.font.size = Pt(18.5)
    rt.font.color.rgb = TEXT_RGB

    p_sub = doc.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(5)
    rs = p_sub.add_run(
        "Supplier Quality, Lead Time Risk, Inventory Triage, and Transport Performance Across 100 SKUs"
    )
    rs.font.size = Pt(10.5)
    rs.font.color.rgb = MUTED_RGB

    p_meta = doc.add_paragraph()
    p_meta.paragraph_format.space_before = Pt(0)
    p_meta.paragraph_format.space_after = Pt(6)
    rm = p_meta.add_run(
        "Portfolio project   |   Source: data/supply_chain_data.csv (100 SKUs, 24 columns)   |   "
        "Companion Dashboard: Power BI (Overview, Supplier Quality, Inventory & Logistics, About the Data)"
    )
    rm.font.size = Pt(8.6)
    rm.font.color.rgb = MUTED_RGB
    add_bottom_border_to_paragraph(p_meta, TEAL_HEX, size="12")

    # -----------------------------------------------------------------------
    # EXECUTIVE SUMMARY (conclusion first: 3 findings, 3 actions)
    # -----------------------------------------------------------------------
    doc.core_properties.title = "Supply Chain Performance Analysis Report"
    doc.core_properties.author = ""
    doc.add_heading("Executive Summary", level=1)
    add_body(
        doc,
        f"Across 100 SKUs generating {ov['total_revenue_rounded']:,} currency units in revenue and "
        f"{ov['total_units_sold']:,} units sold, the primary operational risk is supplier quality rather than "
        f"transport cost. Among the {ov['inspection_completed']} SKUs with a completed quality inspection, "
        f"{ov['inspection_fail']} failed ({ov['overall_fail_rate_pct']:.1f}% fail rate), while "
        f"{ov['inspection_pending']} SKUs remain pending inspection. Meanwhile, {ls['sku_count']} SKUs have "
        f"stock below 20 units, placing {ls['revenue_rounded']:,} currency units ({ls['revenue_share_pct']:.1f}% "
        f"of total revenue) at short-term stockout risk.",
        space_after=4.5,
    )

    # Compact KPI summary strip table
    add_styled_table(
        doc,
        headers=[
            "Total Revenue",
            "Units Sold",
            "Transport Cost",
            "Avg Supplier Lead Time",
            "Avg Defect Rate",
            "Inspection Fail Rate",
        ],
        rows=[
            [
                f"{ov['total_revenue_rounded']:,} currency units",
                f"{ov['total_units_sold']:,}",
                f"{ov['total_transport_cost_rounded']:,} ({ov['transport_cost_pct_revenue']:.1f}% of rev)",
                f"{ov['avg_supplier_lead_time_days']:.1f} days",
                f"{ov['avg_defect_rate_pct']:.2f}%",
                f"{ov['overall_fail_rate_pct']:.1f}% ({ov['inspection_fail']} of {ov['inspection_completed']})",
            ]
        ],
        col_widths_mm=[36, 18, 34, 28, 23, 35],
        font_size=8.4,
        cell_pad_tb=45,
    )

    add_body(doc, "", bold_prefix="Three main findings:", space_after=1.5)
    add_bullet(
        doc,
        "1. Supplier fail rates differ sharply across suppliers (p = 0.003): ",
        f"Supplier 4 failed {sup_map['Supplier 4']['fail_count']} of {sup_map['Supplier 4']['inspected_count']} "
        f"inspected SKUs ({sup_map['Supplier 4']['fail_rate_pct']:.1f}%), whereas Supplier 1 had the lowest "
        f"fail rate at {sup_map['Supplier 1']['fail_rate_pct']:.1f}% "
        f"({sup_map['Supplier 1']['fail_count']} of {sup_map['Supplier 1']['inspected_count']}) while contributing "
        f"{sup_map['Supplier 1']['revenue_share_pct']:.1f}% of total revenue.",
    )
    add_bullet(
        doc,
        "2. Longer supplier lead times are associated with higher defect rates (r = 0.30, p = 0.002): ",
        f"Average defect rate rises from {lt_info['bands'][0]['avg_defect_rate_pct']:.2f}% in the 1-10 day band "
        f"to {lt_info['bands'][1]['avg_defect_rate_pct']:.2f}% in the 11-20 day band and "
        f"{lt_info['bands'][2]['avg_defect_rate_pct']:.2f}% in the 21-30 day band.",
    )
    add_bullet(
        doc,
        "3. Most low-stock SKUs cannot be reordered safely today: ",
        f"Of {ls['sku_count']} low-stock SKUs ({ls['revenue_share_pct']:.1f}% of revenue), only "
        f"{act_map['Reorder now']['sku_count']} passed inspection ({act_map['Reorder now']['revenue_rounded']:,} "
        f"currency units). Another {act_map['Inspect first']['sku_count']} are pending inspection "
        f"({act_map['Inspect first']['revenue_rounded']:,} currency units), and "
        f"{act_map['Fix quality first']['sku_count']} failed inspection "
        f"({act_map['Fix quality first']['revenue_rounded']:,} currency units), including SKU68 at zero stock.",
    )

    add_body(doc, "", bold_prefix="Three priority actions:", space_after=1.5)
    add_bullet(
        doc,
        "1. Hold expansion with Supplier 4 and run a supplier quality audit: ",
        "Verify root causes for the 12 failed inspections and review Supplier 5 (70.0% fail rate) before placing "
        "repeat orders, while checking capacity at Supplier 1 as a lower-fail benchmark.",
    )
    add_bullet(
        doc,
        "2. Triage the 27 low-stock SKUs in three separate queues: ",
        "Reorder the 6 passed SKUs immediately, prioritize incoming inspection for the 11 pending SKUs, and "
        "resolve quality issues on the 10 failed SKUs (starting with zero-stock SKU68) before replenishment.",
    )
    add_bullet(
        doc,
        "3. Tighten incoming quality checks on SKUs with lead times over 10 days and match transport mode to speed needs: ",
        "Use Road (4.7 days) or Air (5.1 days) when shorter shipping time is needed compared with Rail (6.6 days) "
        "and Sea (7.1 days), without assuming unconfirmed cost differences across modes or routes.",
    )

    # -----------------------------------------------------------------------
    # 1. BUSINESS QUESTIONS
    # -----------------------------------------------------------------------
    doc.add_heading("1. Business Questions", level=1)
    add_body(
        doc,
        "A junior procurement or supply chain analyst reviewing a single snapshot of SKU records needs clear, "
        "decision-oriented questions. This report and its companion Power BI dashboard answer four questions:",
        space_after=3.0,
    )
    add_bullet(
        doc,
        "Q1. Supplier quality: ",
        "Which suppliers show the highest inspection fail rates and defect rates, and how much revenue depends on them?",
    )
    add_bullet(
        doc,
        "Q2. Lead time and product quality: ",
        "Are longer supplier lead times associated with higher defect rates across the SKU catalog?",
    )
    add_bullet(
        doc,
        "Q3. Inventory risk triage: ",
        "Which low-stock SKUs can be reordered immediately, which must be inspected first, and which require quality "
        "fixes before reordering?",
    )
    add_bullet(
        doc,
        "Q4. Transport performance: ",
        "Do shipping times and transport costs per SKU differ meaningfully by transport mode or route, or do observed "
        "differences fall within random variation?",
    )

    # -----------------------------------------------------------------------
    # 2. DATA AND METHOD
    # -----------------------------------------------------------------------
    doc.add_heading("2. Data and Method", level=1)

    doc.add_heading("2.1 Source Data, Cleaning, and Assumptions", level=2)
    add_body(
        doc,
        f"The analysis uses data/supply_chain_data.csv, containing {m['dataset']['row_count']} rows (one row per SKU, "
        f"SKU0 through SKU99) across {m['dataset']['column_count']} columns covering skincare (40 SKUs), haircare "
        f"(34 SKUs), and cosmetics (26 SKUs). Data quality checks confirmed zero missing values and zero duplicate SKUs. "
        f"During Power Query preparation, Product type values were standardized to proper case (Cosmetics, Haircare, "
        f"Skincare), numeric columns were typed explicitly, and two helper fields were derived: Lead Time Band "
        f"(1-10 days, 11-20 days, 21-30 days) and Stock Action (Stock OK, Reorder now, Inspect first, Fix quality first).",
    )
    add_body(
        doc,
        "Because the source CSV does not include a data dictionary or currency label, four explicit project assumptions "
        "are documented consistently across both this report and the Power BI About the Data page: (1) Lead time is "
        "interpreted as Supplier Lead Time in days; (2) Lead times is interpreted as Customer Lead Time and is not used "
        "in supplier performance metrics; (3) Costs is interpreted as Transport Cost, expressed in currency units; and "
        "(4) Stock levels below 20 units define the Low Stock threshold.",
    )

    doc.add_heading("2.2 Star Schema Data Model", level=2)
    add_body(
        doc,
        "Rather than reporting directly off a flat CSV table, the companion Power BI semantic model organizes the data "
        "into a clean star schema with one fact table, three dimension tables, and a dedicated measures table. "
        "Foreign keys in FactSupply are hidden so report users filter exclusively through the dimension tables.",
        space_after=3.5,
    )
    add_styled_table(
        doc,
        headers=["Table", "Role", "Key / Granularity", "Purpose in Model"],
        rows=[
            [
                "FactSupply",
                "Fact table",
                "100 rows (1 row per SKU)",
                "Stores revenue, units sold, stock level, lead time, defect rate, inspection status, shipping time, transport cost, and derived bands/actions.",
            ],
            [
                "DimSupplier",
                "Dimension",
                "5 suppliers (Supplier 1-5)",
                "Many-to-one filter on FactSupply[Supplier] for supplier scorecards and cross-filtering.",
            ],
            [
                "DimProductType",
                "Dimension",
                "3 product types",
                "Many-to-one filter on FactSupply[Product Type] (Cosmetics, Haircare, Skincare).",
            ],
            [
                "DimTransport",
                "Dimension",
                "4 transport modes",
                "Many-to-one filter on FactSupply[Transport Mode] (Air, Rail, Road, Sea).",
            ],
            [
                "_Measures",
                "Measures table",
                "18 explicit DAX measures",
                "Centralizes Sales, Supplier, Quality, Inventory, and Logistics calculations.",
            ],
        ],
        col_widths_mm=[31, 24, 38, 81],
        font_size=8.4,
        cell_pad_tb=45,
    )

    doc.add_heading("2.3 Key Measures and Statistical Checks", level=2)
    add_body(
        doc,
        "Core KPIs follow transparent definitions: Fail Rate % equals Failed SKUs divided by Inspected SKUs "
        "(Fail + Pass), excluding the 41 Pending SKUs from the denominator so uninspected items do not artificially "
        "lower the fail rate. Avg Defect Rate % is the simple average of SKU defect rates (already stored as percent "
        "values). Because 100 SKUs split into small subgroups can produce noisy averages, pre-computed permutation tests "
        "were used to check which group differences stand out from random chance (p < 0.05) and which do not. Full "
        "measure formulas are listed in Appendix A.",
    )

    # -----------------------------------------------------------------------
    # 3. FINDINGS
    # -----------------------------------------------------------------------
    doc.add_heading("3. Findings", level=1)
    add_body(
        doc,
        f"Across the full catalog, total revenue is {ov['total_revenue_rounded']:,} currency units on "
        f"{ov['total_units_sold']:,} units sold, with total transport cost of {ov['total_transport_cost_rounded']:,} "
        f"currency units ({ov['transport_cost_pct_revenue']:.1f}% of revenue). Average supplier lead time is "
        f"{ov['avg_supplier_lead_time_days']:.1f} days, average defect rate is {ov['avg_defect_rate_pct']:.2f}%, and "
        f"the inspection breakdown is {ov['inspection_pass']} Pass, {ov['inspection_fail']} Fail, and "
        f"{ov['inspection_pending']} Pending (overall fail rate {ov['overall_fail_rate_pct']:.1f}%). "
        f"The Overview page of the Power BI dashboard summarizes these portfolio totals.",
        space_after=3.0,
    )
    add_dashboard_placeholder(
        doc,
        "[[DASHBOARD_1]]",
        "Dashboard View 1: Power BI Overview page summarizing portfolio KPIs, revenue by supplier, and inspection split.",
    )

    # --- 3.1 Supplier quality ---
    doc.add_heading("3.1 Supplier Quality", level=2)
    add_body(
        doc,
        f"Inspection fail rates vary substantially by supplier, and a permutation test confirms this spread is unlikely "
        f"to occur by chance (p = {p_sig['fail_rate_by_supplier_p']:.3f}). Supplier 4 failed all "
        f"{sup_map['Supplier 4']['fail_count']} of its {sup_map['Supplier 4']['inspected_count']} inspected SKUs "
        f"({sup_map['Supplier 4']['fail_rate_pct']:.1f}% fail rate), with zero passed SKUs and "
        f"{sup_map['Supplier 4']['pending_count']} still pending. Supplier 5 posted a "
        f"{sup_map['Supplier 5']['fail_rate_pct']:.1f}% fail rate ({sup_map['Supplier 5']['fail_count']} of "
        f"{sup_map['Supplier 5']['inspected_count']}), followed by Supplier 2 at "
        f"{sup_map['Supplier 2']['fail_rate_pct']:.1f}% ({sup_map['Supplier 2']['fail_count']} of "
        f"{sup_map['Supplier 2']['inspected_count']}) and Supplier 3 at {sup_map['Supplier 3']['fail_rate_pct']:.1f}% "
        f"({sup_map['Supplier 3']['fail_count']} of {sup_map['Supplier 3']['inspected_count']}). Supplier 1 recorded "
        f"the lowest fail rate at {sup_map['Supplier 1']['fail_rate_pct']:.1f}% "
        f"({sup_map['Supplier 1']['fail_count']} of {sup_map['Supplier 1']['inspected_count']}) while generating the "
        f"largest share of revenue ({sup_map['Supplier 1']['revenue_rounded']:,} currency units, "
        f"{sup_map['Supplier 1']['revenue_share_pct']:.1f}% of total).",
    )
    add_body(
        doc,
        f"Two cautions apply when reading this scorecard. First, average defect rates by supplier range from "
        f"{sup_map['Supplier 1']['avg_defect_rate_pct']:.2f}% (Supplier 1) to "
        f"{sup_map['Supplier 5']['avg_defect_rate_pct']:.2f}% (Supplier 5), but the permutation test shows this "
        f"difference is not distinguishable from chance (p = {p_ns['avg_defect_rate_by_supplier_p']:.2f}). "
        f"Second, Supplier 3 has only {sup_map['Supplier 3']['inspected_count']} inspected SKUs and "
        f"{sup_map['Supplier 3']['pending_count']} pending SKUs, so its 60.0% fail rate should be treated as tentative "
        f"until pending inspections close.",
        space_after=3.5,
    )

    sup_rows = []
    sup_ordered = sorted(m["suppliers"], key=lambda s: s["fail_rate_exact_pct"], reverse=True)
    for s in sup_ordered:
        sup_rows.append(
            [
                s["supplier"],
                str(s["sku_count"]),
                f"{s['fail_count']} of {s['inspected_count']}",
                f"{s['fail_rate_pct']:.1f}%",
                str(s["pending_count"]),
                f"{s['avg_defect_rate_pct']:.2f}%",
                f"{s['avg_supplier_lead_time_days']:.1f}",
                f"{s['revenue_rounded']:,} ({s['revenue_share_pct']:.1f}%)",
            ]
        )
    add_styled_table(
        doc,
        headers=[
            "Supplier",
            "SKUs",
            "Failed / Insp.",
            "Fail Rate",
            "Pending",
            "Avg Defect",
            "Avg LT (d)",
            "Revenue (Share)",
        ],
        rows=sup_rows,
        col_widths_mm=[24, 13, 24, 19, 16, 20, 19, 39],
        right_align_cols={1, 2, 3, 4, 5, 6, 7},
        font_size=8.4,
        cell_pad_tb=45,
        highlight_rows={0},
        highlight_cols={0, 2, 3},
    )

    add_chart_with_caption(
        doc,
        chart_paths["fail_rate_by_supplier"],
        "Figure 1: Inspection fail rate by supplier (Fail / Inspected, excluding pending SKUs). Supplier 4 failed 12 of 12 inspected SKUs (p = 0.003).",
        width_inches=4.9,
    )

    # --- 3.2 Lead time and defects ---
    doc.add_heading("3.2 Lead Time and Defects", level=2)
    add_body(
        doc,
        f"Across all 100 SKUs, supplier lead time is positively correlated with defect rate (r = {lt_info['pearson_r']:.2f}). "
        f"Grouping SKUs into three 10-day lead time bands highlights a clear step up after 10 days: SKUs in the 1-10 day "
        f"band (n = {lt_info['bands'][0]['sku_count']}) average {lt_info['bands'][0]['avg_defect_rate_pct']:.2f}% defects, "
        f"compared with {lt_info['bands'][1]['avg_defect_rate_pct']:.2f}% in the 11-20 day band "
        f"(n = {lt_info['bands'][1]['sku_count']}) and {lt_info['bands'][2]['avg_defect_rate_pct']:.2f}% in the 21-30 day "
        f"band (n = {lt_info['bands'][2]['sku_count']}). Comparing SKUs above 10 days (average "
        f"{lt_info['gt_10_days_avg_defect_pct']:.2f}%, n = {lt_info['gt_10_days_sku_count']}) against 10 days or fewer "
        f"(average {lt_info['le_10_days_avg_defect_pct']:.2f}%, n = {lt_info['le_10_days_sku_count']}), the permutation "
        f"test shows this gap is unlikely to be chance (p = {p_sig['defect_rate_gt10_vs_le10_days_p']:.3f}).",
    )
    add_body(
        doc,
        "Importantly, this pattern is an association rather than proof of causation. Longer lead times may coincide "
        "with more complex production runs, tighter batch scheduling, or less frequent quality feedback, and the single "
        "snapshot cannot tell which factor drives the other. Practically, however, procurement and quality teams can "
        "use the 10-day mark as a screening signal for tighter incoming inspection.",
        space_after=3.0,
    )

    add_chart_with_caption(
        doc,
        chart_paths["defect_rate_by_lead_time"],
        "Figure 2: Simple average defect rate by supplier lead time band. Defect rates are higher above 10 days (r = 0.30, p = 0.002).",
        width_inches=4.9,
    )
    add_dashboard_placeholder(
        doc,
        "[[DASHBOARD_2]]",
        "Dashboard View 2: Power BI Supplier Quality page showing supplier scorecard, fail rates, and lead time vs defect rate.",
    )

    # --- 3.3 Inventory risk ---
    doc.add_heading("3.3 Inventory Risk", level=2)
    add_body(
        doc,
        f"Using the project assumption of low stock below 20 units, {ls['sku_count']} of 100 SKUs are at low stock, "
        f"representing {ls['revenue_rounded']:,} currency units or {ls['revenue_share_pct']:.1f}% of total revenue. "
        f"Treating all 27 items as immediate reorders would be a procurement mistake because most of them have unresolved "
        f"or failed quality inspections. Splitting low-stock SKUs by inspection status produces three distinct action queues:",
        space_after=2.5,
    )
    add_bullet(
        doc,
        f"Reorder now (Pass - {act_map['Reorder now']['sku_count']} SKUs, {act_map['Reorder now']['revenue_rounded']:,} currency units): ",
        "These items passed quality inspection and can be replenished directly without waiting for remediation.",
    )
    add_bullet(
        doc,
        f"Inspect first (Pending - {act_map['Inspect first']['sku_count']} SKUs, {act_map['Inspect first']['revenue_rounded']:,} currency units): ",
        "This is the largest revenue-at-risk queue. Completing pending quality checks quickly prevents both stockouts "
        "and accidental purchase orders for poor-quality batches.",
    )
    add_bullet(
        doc,
        f"Fix quality first (Fail - {act_map['Fix quality first']['sku_count']} SKUs, {act_map['Fix quality first']['revenue_rounded']:,} currency units): ",
        "These SKUs failed inspection and require corrective action or an alternative supplier before replenishment. "
        "Notably, SKU68 (Supplier 2, Haircare, 3,550 currency units in revenue) is already at 0 units in stock and has "
        "a Fail inspection status, making it the single most urgent case for joint buyer and quality intervention.",
    )

    add_chart_with_caption(
        doc,
        chart_paths["low_stock_by_action"],
        "Figure 3: Low-stock SKUs (< 20 units) grouped by inspection-based action queue, with revenue in currency units.",
        width_inches=4.9,
    )

    # --- 3.4 Transport ---
    doc.add_heading("3.4 Transport", level=2)
    add_body(
        doc,
        f"Total transport cost is {ov['total_transport_cost_rounded']:,} currency units, equal to "
        f"{ov['transport_cost_pct_revenue']:.1f}% of total revenue. Across the four transport modes, average shipping "
        f"time differs meaningfully (permutation test p = {p_sig['shipping_time_by_mode_p']:.3f}): Road is fastest at "
        f"{mode_map['Road']['avg_shipping_days']:.1f} days (n = {mode_map['Road']['sku_count']}), followed closely by "
        f"Air at {mode_map['Air']['avg_shipping_days']:.1f} days (n = {mode_map['Air']['sku_count']}), while Rail "
        f"averages {mode_map['Rail']['avg_shipping_days']:.1f} days (n = {mode_map['Rail']['sku_count']}) and Sea "
        f"averages {mode_map['Sea']['avg_shipping_days']:.1f} days (n = {mode_map['Sea']['sku_count']}).",
    )
    add_body(
        doc,
        f"By contrast, observed differences in average transport cost per SKU are not distinguishable from random "
        f"chance. Although Sea shows a lower sample average ({mode_map['Sea']['avg_transport_cost_per_sku']:,} "
        f"currency units per SKU) than Rail ({mode_map['Rail']['avg_transport_cost_per_sku']:,}), Road "
        f"({mode_map['Road']['avg_transport_cost_per_sku']:,}), and Air ({mode_map['Air']['avg_transport_cost_per_sku']:,}), "
        f"the mode cost test gives p = {p_ns['transport_cost_by_mode_p']:.2f}. Similarly, average transport cost per "
        f"SKU varies across routes from {route_map['Route A']['avg_transport_cost_per_sku']:,} on Route A (n = "
        f"{route_map['Route A']['sku_count']}) and {route_map['Route C']['avg_transport_cost_per_sku']:,} on Route C "
        f"(n = {route_map['Route C']['sku_count']}) to {route_map['Route B']['avg_transport_cost_per_sku']:,} on "
        f"Route B (n = {route_map['Route B']['sku_count']}), but this spread also fails to stand out from chance "
        f"(p = {p_ns['transport_cost_by_route_p']:.2f}). Operational decisions should therefore rely on the confirmed "
        f"shipping-time difference rather than claiming unverified freight savings from switching modes or routes.",
        space_after=3.5,
    )

    # Compact transport mode & route summary table
    t_rows = []
    for x in m["transport"]["by_mode"]:
        t_rows.append(
            [
                f"Mode: {x['mode']}",
                str(x["sku_count"]),
                f"{x['avg_shipping_days']:.1f} days",
                f"{x['avg_transport_cost_per_sku']:,}",
                "Time differs (p = 0.005); cost n.s. (p = 0.27)",
            ]
        )
    for r in m["transport"]["by_route"]:
        t_rows.append(
            [
                f"Route: {r['route']}",
                str(r["sku_count"]),
                f"{r['avg_shipping_days']:.1f} days",
                f"{r['avg_transport_cost_per_sku']:,}",
                "Route cost n.s. (p = 0.14)",
            ]
        )
    add_styled_table(
        doc,
        headers=[
            "Transport Group",
            "SKUs",
            "Avg Shipping Time",
            "Avg Cost / SKU (currency units)",
            "Permutation Test Note",
        ],
        rows=t_rows,
        col_widths_mm=[30, 14, 30, 42, 58],
        right_align_cols={1, 2, 3},
        font_size=8.3,
        cell_pad_tb=40,
    )

    add_chart_with_caption(
        doc,
        chart_paths["shipping_days_by_mode"],
        "Figure 4: Average shipping time in days by transport mode. Road and Air are about two days faster than Rail and Sea (p = 0.005).",
        width_inches=4.9,
    )
    add_dashboard_placeholder(
        doc,
        "[[DASHBOARD_3]]",
        "Dashboard View 3: Power BI Inventory & Logistics page showing low-stock action triage and transport mode comparison.",
    )

    # -----------------------------------------------------------------------
    # 4. RECOMMENDATIONS
    # -----------------------------------------------------------------------
    doc.add_heading("4. Recommendations", level=1)
    add_body(
        doc,
        "The table below translates the findings into practical next steps with clear role ownership and measurable "
        "KPIs. Because the dataset is a single static snapshot without baseline cost targets or timelines, no savings "
        "amounts or arbitrary numeric targets are invented.",
        space_after=3.5,
    )
    add_styled_table(
        doc,
        headers=["Action", "Suggested Owner Role", "KPI to Track"],
        rows=[
            [
                "1. Audit Supplier 4 (12 of 12 failed) and review Supplier 5 (7 of 10 failed); pause volume growth "
                "until corrective action plans close, and evaluate Supplier 1 capacity for critical SKUs.",
                "Procurement / Buyer and Supplier Quality Engineer",
                "Supplier Fail Rate % (Fail / Inspected); % of corrective actions closed; repeat inspection pass rate.",
            ],
            [
                "2. Execute the three-queue low-stock triage: reorder the 6 passed SKUs immediately, fast-track "
                "inspection on the 11 pending SKUs, and resolve quality on the 10 failed SKUs starting with zero-stock SKU68.",
                "Inventory Planner, Quality Control Team, and Buyer",
                "Low Stock SKUs count (< 20 units); Pending SKUs cleared; stockout count (SKUs at 0 units); Low Stock Revenue %.",
            ],
            [
                "3. Apply tighter incoming inspection sampling to SKUs with supplier lead times over 10 days, and "
                "select Road or Air over Rail or Sea when replenishment urgency requires faster transit.",
                "Quality Control Lead and Logistics Coordinator",
                "Avg Defect Rate % by Lead Time Band (<=10d vs >10d); Avg Shipping Time by transport mode.",
            ],
            [
                "4. Close data-tracking gaps before operational rollout: add order, promise, and receipt dates; publish "
                "a formal data dictionary with currency units; reconcile revenue vs price x units; clear the 41 pending inspections.",
                "Supply Chain Analyst and ERP / Data Owner",
                "Pending Inspection % of catalog; On-Time In-Full (OTIF) once dates exist; % of records passing data validation.",
            ],
        ],
        col_widths_mm=[82, 41, 51],
        font_size=8.6,
        cell_pad_tb=55,
    )

    # -----------------------------------------------------------------------
    # 5. LIMITATIONS
    # -----------------------------------------------------------------------
    doc.add_heading("5. Limitations", level=1)
    add_body(
        doc,
        "Six limitations govern how these results should be interpreted and explained in a business review or interview:",
        space_after=2.5,
    )
    add_bullet(
        doc,
        "No date columns: ",
        "The file contains no order date, promised delivery date, or receipt date, so time trends, seasonality, "
        "inventory turnover over time, and On-Time In-Full (OTIF) delivery performance cannot be calculated.",
    )
    add_bullet(
        doc,
        "Small subgroup sizes: ",
        "Splitting 100 SKUs across suppliers, modes, or lead time bands produces small groups. For example, Supplier 3 "
        "has only 5 inspected SKUs (and 10 pending), so percentage metrics for small groups have wide uncertainty.",
    )
    add_bullet(
        doc,
        "Revenue reconciliation gap: ",
        f"Revenue generated does not equal Price x Number of products sold (within 5%) for "
        f"{m['dataset']['revenue_not_equal_price_x_units_gt_5pct_count']} of 100 SKUs. Because no discount, currency, "
        f"or time-window explanation is provided, Revenue generated is used as given in the source file.",
    )
    add_bullet(
        doc,
        "Likely synthetic practice dataset: ",
        "The decoupled relationship between price, units sold, and revenue, together with uniform-looking numeric "
        "ranges, indicates that the file looks like a synthetic practice dataset. The results therefore demonstrate "
        "a structured analytical workflow rather than the financial performance of a real company.",
    )
    add_bullet(
        doc,
        "Large pending inspection backlog: ",
        f"{ov['inspection_pending']} of 100 SKUs are still in Pending status. Excluding pending SKUs from the fail-rate "
        f"denominator prevents understating known failures, but supplier rankings could change once those inspections finish.",
    )
    add_bullet(
        doc,
        "Assumed column meanings and missing currency: ",
        "With no data dictionary, Lead time is assumed to be supplier lead time, Lead times is assumed to be customer "
        "lead time (unused), Costs is assumed to be transport cost, and low stock is defined at fewer than 20 units. "
        "Currency is unspecified and reported throughout as currency units.",
    )

    # -----------------------------------------------------------------------
    # APPENDIX
    # -----------------------------------------------------------------------
    doc.add_heading("Appendix", level=1)

    doc.add_heading("Appendix A: Measure Definitions", level=2)
    add_body(
        doc,
        "All measures match the DAX definitions in the companion Power BI model (_Measures.tmdl) and the Python "
        "verification script (report/build_report.py).",
        space_after=3.0,
    )
    add_styled_table(
        doc,
        headers=["Measure / Derived Field", "Definition / Formula", "Unit / Notes"],
        rows=[
            ["Total Revenue", "SUM(FactSupply[Revenue])", "Currency units (used as given in source CSV)"],
            ["Units Sold", "SUM(FactSupply[Units Sold Qty])", "Units"],
            ["SKU Count", "COUNTROWS(FactSupply)", "Count of SKUs (1 row per SKU)"],
            ["Revenue Share %", "Total Revenue / Total Revenue across selected suppliers", "Percent"],
            ["Avg Supplier Lead Time", "AVERAGE(FactSupply[Supplier Lead Time])", "Days (source column: Lead time; assumed)"],
            ["Avg Defect Rate %", "AVERAGE(FactSupply[Defect Rate]) / 100", "Simple mean across SKUs (source already in %)"],
            ["Inspected SKUs", "Passed SKUs + Failed SKUs", "Excludes 41 Pending SKUs"],
            ["Fail Rate %", "Failed SKUs / Inspected SKUs", "Percent; pending SKUs excluded from denominator"],
            ["Low Stock SKUs", "COUNTROWS where Stock Level < 20", "Project assumption (< 20 units)"],
            ["Low Stock Revenue & %", "SUM(Revenue) for Stock Level < 20; divided by Total Revenue", "Currency units and % of total revenue"],
            ["Stock Action (derived)", "Stock >= 20: Stock OK; < 20 & Pass: Reorder now; Pending: Inspect first; Fail: Fix quality first", "Categorical triage field"],
            ["Lead Time Band (derived)", "1-10 days, 11-20 days, 21-30 days based on Supplier Lead Time", "Sorted 1, 2, 3"],
            ["Total Transport Cost", "SUM(FactSupply[Transport Cost Amount])", "Currency units (source column: Costs; assumed)"],
            ["Transport Cost % Revenue", "Total Transport Cost / Total Revenue", "Percent"],
            ["Transport Cost per SKU", "Total Transport Cost / SKU Count", "Currency units per SKU"],
            ["Avg Shipping Time", "AVERAGE(FactSupply[Shipping Time])", "Days"],
        ],
        col_widths_mm=[42, 82, 50],
        font_size=8.1,
        cell_pad_tb=34,
    )

    doc.add_heading("Appendix B: Low-Stock SKUs and Recommended Action (27 SKUs)", level=2)
    add_body(
        doc,
        "Complete list of all 27 SKUs with Stock Level below 20 units, ordered by action priority (Fix quality first, "
        "Inspect first, Reorder now), then lowest stock level, then highest revenue. Revenue is in currency units.",
        space_after=3.0,
    )

    ls_rows = []
    zero_highlight_indices = set()
    for idx, item in enumerate(ls["skus"]):
        if item["stock_level"] == 0:
            zero_highlight_indices.add(idx)
        ls_rows.append(
            [
                item["sku"],
                item["product_type"],
                item["supplier"],
                str(item["stock_level"]),
                item["inspection_result"],
                f"{item['defect_rate_pct']:.2f}%",
                str(item["supplier_lead_time_days"]),
                f"{item['revenue_rounded']:,}",
                item["action"],
            ]
        )

    add_styled_table(
        doc,
        headers=[
            "SKU",
            "Product",
            "Supplier",
            "Stock",
            "Inspection",
            "Defect %",
            "LT (d)",
            "Revenue",
            "Action",
        ],
        rows=ls_rows,
        col_widths_mm=[15, 20, 21, 13, 20, 17, 13, 21, 34],
        right_align_cols={3, 5, 6, 7},
        font_size=7.9,
        cell_pad_tb=26,
        highlight_rows=zero_highlight_indices,
        highlight_cols={0, 3, 8},
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))


# ---------------------------------------------------------------------------
# 5. Post-build verification of the generated DOCX
# ---------------------------------------------------------------------------
def inspect_docx(docx_path: Path) -> dict[str, Any]:
    doc = Document(str(docx_path))
    headings = []
    all_text_parts = []
    placeholders_found = []

    for p in doc.paragraphs:
        txt = p.text.strip()
        all_text_parts.append(p.text)
        if p.style and p.style.name.startswith("Heading"):
            headings.append({"style": p.style.name, "text": txt})
        if txt in {"[[DASHBOARD_1]]", "[[DASHBOARD_2]]", "[[DASHBOARD_3]]"}:
            placeholders_found.append(txt)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                all_text_parts.append(cell.text)

    combined_text = "\n".join(all_text_parts)
    assert "\u2014" not in combined_text, "Em dash found in document!"
    assert "$" not in combined_text, "Dollar sign ($) found in document! Use 'currency units'."
    assert not placeholders_found, f"Screenshots missing for {placeholders_found}"

    image_count = len(doc.inline_shapes)
    table_count = len(doc.tables)
    assert image_count == 7, f"Expected 4 charts and 3 screenshots, got {image_count}"

    return {
        "headings": headings,
        "table_count": table_count,
        "image_count": image_count,
        "placeholders_found": placeholders_found,
    }


def main() -> None:
    df, raw_col_count = load_and_prepare_data(DATA_PATH)
    metrics = compute_metrics(df, raw_col_count)
    verify_reference_figures(metrics)

    JSON_PATH.parent.mkdir(parents=True, exist_ok=True)
    with open(JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(metrics, f, indent=2)

    chart_paths = build_charts(metrics, CHARTS_DIR)
    build_docx_report(metrics, chart_paths, DOCX_PATH)
    summary = inspect_docx(DOCX_PATH)

    print("All reference figure assertions PASSED.")
    print(f"Verified figures JSON: {JSON_PATH}")
    print(f"Charts generated ({len(chart_paths)}):")
    for k, p in chart_paths.items():
        print(f"  - {k}: {p}")
    print(f"Word report generated: {DOCX_PATH}")
    print(f"Tables: {summary['table_count']} | Embedded images: {summary['image_count']}")
    print("Headings:")
    for h in summary["headings"]:
        print(f"  [{h['style']}] {h['text']}")


if __name__ == "__main__":
    main()
