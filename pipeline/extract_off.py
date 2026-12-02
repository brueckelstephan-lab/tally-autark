#!/usr/bin/env python3
"""Streamt den Open-Food-Facts-CSV-Dump von stdin und schreibt nur DACH-Produkte
mit den noetigen Spalten als TSV nach stdout. Aufruf:
curl -sL <csv.gz> | zcat | python extract_off.py > off_dach.tsv
"""
import sys, csv

KEEP = [
    "code", "product_name", "generic_name", "brands", "quantity", "serving_size",
    "serving_quantity", "countries_tags", "categories_tags", "pnns_groups_2",
    "unique_scans_n", "popularity_tags", "completeness", "nutriscore_grade",
    "states_tags", "data_quality_errors_tags", "image_nutrition_url", "last_modified_t",
    "energy-kcal_100g", "energy-kj_100g", "fat_100g", "saturated-fat_100g",
    "carbohydrates_100g", "sugars_100g", "fiber_100g", "proteins_100g", "salt_100g",
    "sodium_100g", "alcohol_100g", "cholesterol_100g", "trans-fat_100g",
    "polyols_100g", "starch_100g",
    "vitamin-a_100g", "vitamin-d_100g", "vitamin-e_100g", "vitamin-k_100g",
    "vitamin-c_100g", "vitamin-b1_100g", "vitamin-b2_100g", "vitamin-pp_100g",
    "vitamin-b6_100g", "vitamin-b9_100g", "vitamin-b12_100g",
    "calcium_100g", "iron_100g", "magnesium_100g", "potassium_100g", "zinc_100g",
    "phosphorus_100g", "iodine_100g",
]
MARKS = (b"en:germany", b"en:austria", b"en:switzerland")

def main():
    inp = sys.stdin.buffer
    header = inp.readline().rstrip(b"\r\n").decode("utf-8").split("\t")
    idx = {n: i for i, n in enumerate(header)}
    pos = [idx[k] for k in KEEP]
    cidx = idx["countries_tags"]
    out = sys.stdout
    out.write("\t".join(KEEP) + "\n")
    total = kept = 0
    for raw in inp:
        total += 1
        if total % 500000 == 0:
            print(f"zeilen={total} behalten={kept}", file=sys.stderr, flush=True)
        if not any(m in raw for m in MARKS):
            continue
        parts = raw.rstrip(b"\r\n").split(b"\t")
        if len(parts) <= cidx:
            continue
        c = parts[cidx]
        if not any(m in c for m in MARKS):
            continue
        row = []
        for p in pos:
            v = parts[p].decode("utf-8", "replace") if p < len(parts) else ""
            row.append(v.replace("\t", " ").replace("\n", " "))
        out.write("\t".join(row) + "\n")
        kept += 1
    print(f"fertig zeilen={total} behalten={kept}", file=sys.stderr, flush=True)

if __name__ == "__main__":
    main()
