#!/usr/bin/env python3
"""Recompute and verify published EPJ Research Infrastructures statistics
(DOI: 10.1007/s41781-026-00180-9) from output/extracted_data.csv.
"""

from collections import Counter
import json
from pathlib import Path
import pandas as pd

SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = SCRIPT_DIR / "output"

COUNTRY_MAP = {
    "USA": "United States",
    "United States of America": "United States",
    "China": "China",
    "PR China": "China",
    "People's Republic of China": "China",
    "UK": "United Kingdom",
    "Republic of Korea": "South Korea",
    "Korea": "South Korea",
}

HIC_COUNTRIES = {
    "United States", "Japan", "Germany", "Italy", "United Kingdom", "Canada",
    "Australia", "France", "Spain", "South Korea", "Netherlands", "Sweden",
    "Switzerland", "Belgium", "Austria", "Denmark", "Finland", "Norway",
    "Ireland", "Israel", "Singapore", "New Zealand", "Portugal", "Greece",
    "Czech Republic", "Poland", "Saudi Arabia", "Chile", "Hungary", "Croatia",
    "Slovakia", "Slovenia", "Lithuania", "Latvia", "Estonia", "Luxembourg",
    "Iceland", "Cyprus", "Malta", "Taiwan", "Hong Kong", "Qatar", "UAE",
    "Kuwait", "Oman", "Bahrain", "Romania", "Bulgaria", "Uruguay", "Panama",
    "Puerto Rico",
}


def main() -> int:
    df = pd.read_csv(OUTPUT_DIR / "extracted_data.csv")
    raw_ncols = int(df.shape[1])
    pmids_df = pd.read_csv(OUTPUT_DIR / "sampled_pmids.csv")
    sw = df[df["software_count"] > 0]
    pmc = df[df["has_pmc_fulltext"] == True]  # noqa: E712
    nopmc = df[df["has_pmc_fulltext"] == False]  # noqa: E712
    pmc_sw = pmc[pmc["software_count"] > 0]
    comm_cost = df[df["estimated_replication_cost_usd"] > 0]["estimated_replication_cost_usd"]

    sw_counter = Counter()
    for cell in df["software_mentioned"].dropna():
        for item in str(cell).split("; "):
            item = item.strip()
            if item and item != "nan":
                sw_counter[item] += 1

    df["country_norm"] = df["country"].map(
        lambda x: COUNTRY_MAP.get(x, x) if pd.notna(x) else x
    )
    df["income_group"] = df["country_norm"].apply(
        lambda x: "HIC" if x in HIC_COUNTRIES else ("LMIC" if pd.notna(x) else None)
    )
    hic_all = df[df["income_group"] == "HIC"]
    lmic_all = df[df["income_group"] == "LMIC"]
    hic_sw = hic_all[hic_all["software_count"] > 0]
    lmic_sw = lmic_all[lmic_all["software_count"] > 0]
    hic_cost = hic_all[hic_all["estimated_replication_cost_usd"] > 0]["estimated_replication_cost_usd"]
    lmic_cost = lmic_all[lmic_all["estimated_replication_cost_usd"] > 0]["estimated_replication_cost_usd"]

    checks = [
        ("total_articles", 10000, int(len(df)), 0),
        ("extracted_columns", 35, raw_ncols, 0),
        ("sampled_pmids_rows", 10000, int(len(pmids_df)), 0),
        ("software_detected_n", 2922, int(len(sw)), 0),
        ("software_detected_pct", 29.2, round(len(sw) / len(df) * 100, 1), 0.1),
        ("commercial_sw_n", 1853, int(sw["has_commercial_software"].sum()), 0),
        ("commercial_sw_pct_of_sw", 63.4, round(sw["has_commercial_software"].mean() * 100, 1), 0.1),
        ("opensource_sw_n", 1653, int(sw["has_opensource_software"].sum()), 0),
        ("opensource_sw_pct_of_sw", 56.6, round(sw["has_opensource_software"].mean() * 100, 1), 0.1),
        ("mean_sw_per_sw_article", 1.75, round(float(sw["software_count"].mean()), 2), 0.01),
        ("version_documented_n", 2015, int((sw["version_mention_rate"] > 0).sum()), 0),
        ("version_documented_pct_of_sw", 69.0, round(float((sw["version_mention_rate"] > 0).mean() * 100), 1), 0.1),
        ("mean_version_rate_sw_pct", 58.3, round(float(sw["version_mention_rate"].mean() * 100), 1), 0.1),
        ("mean_version_rate_all_pct", 17.0, round(float(df["version_mention_rate"].mean() * 100), 1), 0.1),
        ("cost_positive_n", 1791, int(len(comm_cost)), 0),
        ("cost_mean_usd", 1900.0, round(float(comm_cost.mean()), 0), 1.0),
        ("cost_median_usd", 1188.0, round(float(comm_cost.median()), 0), 1.0),
        ("cost_max_usd", 13500.0, round(float(comm_cost.max()), 0), 1.0),
        ("code_available_n", 529, int(df["code_available"].sum()), 0),
        ("code_available_pct_all", 5.3, round(float(df["code_available"].mean() * 100), 1), 0.1),
        ("data_available_n", 367, int(df["data_available"].sum()), 0),
        ("data_available_pct_all", 3.7, round(float(df["data_available"].mean() * 100), 1), 0.1),
        ("pmc_fulltext_n", 4816, int(len(pmc)), 0),
        ("pmc_fulltext_pct", 48.2, round(len(pmc) / len(df) * 100, 1), 0.1),
        ("pmc_sw_detected_n", 2860, int(len(pmc_sw)), 0),
        ("pmc_sw_detected_pct", 59.4, round(len(pmc_sw) / len(pmc) * 100, 1), 0.1),
        ("abstract_only_sw_pct", 1.2, round(float((nopmc["software_count"] > 0).mean() * 100), 1), 0.1),
        ("pmc_commercial_pct_of_sw", 63.3, round(float(pmc_sw["has_commercial_software"].mean() * 100), 1), 0.1),
        ("pmc_version_rate_sw_pct", 59.0, round(float(pmc_sw["version_mention_rate"].mean() * 100), 1), 0.1),
        ("top_sw_R", 890, int(sw_counter["R"]), 0),
        ("top_sw_SPSS", 807, int(sw_counter["SPSS"]), 0),
        ("top_sw_GraphPad_Prism", 410, int(sw_counter["GraphPad Prism"]), 0),
        ("top_sw_MATLAB", 170, int(sw_counter["MATLAB"]), 0),
        ("top_sw_Python", 167, int(sw_counter["Python"]), 0),
        ("top_sw_Microsoft_Excel", 152, int(sw_counter["Microsoft Excel"]), 0),
        ("top_sw_Stata", 101, int(sw_counter["Stata"]), 0),
        ("country_known_n", 9680, int(df["country"].notna().sum()), 0),
        ("hic_n", 3353, int(len(hic_all)), 0),
        ("lmic_n", 6327, int(len(lmic_all)), 0),
        ("hic_commercial_pct_of_sw", 60.1, round(float(hic_sw["has_commercial_software"].mean() * 100), 1), 0.1),
        ("lmic_commercial_pct_of_sw", 65.9, round(float(lmic_sw["has_commercial_software"].mean() * 100), 1), 0.1),
        ("hic_mean_cost_usd", 2144.0, round(float(hic_cost.mean()), 0), 1.0),
        ("lmic_mean_cost_usd", 1717.0, round(float(lmic_cost.mean()), 0), 1.0),
        ("hic_code_avail_pct", 7.7, round(float(hic_all["code_available"].mean() * 100), 1), 0.1),
        ("lmic_code_avail_pct", 4.1, round(float(lmic_all["code_available"].mean() * 100), 1), 0.1),
    ]

    results = []
    failed = 0
    for name, expected, observed, tol in checks:
        ok = bool(abs(observed - expected) <= tol)
        if not ok:
            failed += 1
        results.append({
            "metric": name,
            "expected": expected,
            "observed": observed,
            "tolerance": tol,
            "pass": ok,
        })
        status = "PASS" if ok else "FAIL"
        print(f"[{status}] {name:30s} expected={expected} observed={observed} tol={tol}")

    out_path = OUTPUT_DIR / "reproduction_summary.json"
    out_path.write_text(
        json.dumps({"total_checks": len(checks), "failed": failed, "checks": results}, indent=2) + "\n",
        encoding="utf-8",
    )
    print(f"\nSummary written to {out_path} ({len(checks) - failed}/{len(checks)} passed)")
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
