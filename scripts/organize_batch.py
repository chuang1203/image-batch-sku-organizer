#!/usr/bin/env python3
import argparse
import csv
import hashlib
import os
import re
import shutil
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

NS = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def sanitize_name(value: str) -> str:
    value = (value or "").strip()
    value = re.sub(r"[\\/:*?\"<>|]+", "-", value)
    value = re.sub(r"\s+", " ", value).strip(" .")
    return value or "Unnamed"


def normalize_header(value: str) -> str:
    value = (value or "").strip().lower()
    value = re.sub(r"\s+", " ", value)
    return value


def read_xlsx_mapping(xlsx_path: str):
    with zipfile.ZipFile(xlsx_path) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            shared = [
                "".join((t.text or "") for t in si.findall(".//a:t", NS))
                for si in sst.findall("a:si", NS)
            ]
        sheet = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))

    def cell_value(cell):
        t = cell.attrib.get("t")
        v = cell.find("a:v", NS)
        if v is None:
            isel = cell.find("a:is/a:t", NS)
            return (isel.text if isel is not None else "").strip()
        raw = (v.text or "").strip()
        if t == "s" and raw.isdigit():
            return shared[int(raw)].strip()
        return raw

    rows = []
    for row in sheet.findall(".//a:sheetData/a:row", NS):
        data = {}
        for cell in row.findall("a:c", NS):
            col = re.sub(r"\d+", "", cell.attrib.get("r", ""))
            data[col] = cell_value(cell)
        rows.append(data)

    header_aliases = {
        "nr.": "nr",
        "序号": "nr",
        "sku": "sku",
        "model nr": "sku",
        "款号": "sku",
        "art- nr.": "art_nr",
        "art-nr.": "art_nr",
        "art nr": "art_nr",
        "product name": "product_name",
        "品名": "product_name",
    }

    field_columns = {}
    for data in rows:
        for col, value in data.items():
            alias = header_aliases.get(normalize_header(value))
            if alias and alias not in field_columns:
                field_columns[alias] = col
        if {"nr", "sku"}.issubset(field_columns):
            break

    if not {"nr", "sku"}.issubset(field_columns):
        raise SystemExit("Could not locate required headers for Nr./SKU in workbook")

    nr_col = field_columns["nr"]
    sku_col = field_columns["sku"]
    art_nr_col = field_columns.get("art_nr", sku_col)
    product_name_col = field_columns.get("product_name")

    nr_map = {}
    for data in rows:
        nr_raw = data.get(nr_col, "")
        sku = data.get(sku_col, "").strip()
        art_nr = data.get(art_nr_col, "").strip()
        product_name = (data.get(product_name_col, "") if product_name_col else "").strip()

        try:
            nr = int(float(nr_raw))
        except Exception:
            continue

        if not sku or not art_nr:
            continue

        nr_map[nr] = {
            "sku": sku,
            "art_nr": art_nr,
            "product_name": product_name,
        }

    return nr_map


def list_files(base_dir: str):
    out = []
    for root, _, files in os.walk(base_dir):
        for f in files:
            if f == ".DS_Store":
                continue
            if f.startswith("._"):
                continue
            out.append(os.path.relpath(os.path.join(root, f), base_dir))
    return sorted(out)


def sha256(path: str):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def parse_nr_from_filename(filename: str):
    stem, _ = os.path.splitext(filename)
    m = re.fullmatch(r"\s*(\d+)(?:\s*-\s*([A-Za-z0-9]+))?\s*", stem)
    if not m:
        return None, ""
    return int(m.group(1)), (m.group(2) or "").strip()


def main():
    parser = argparse.ArgumentParser(description="Organize image batch by SKU/Art-Nr from Excel")
    parser.add_argument("--excel", required=True)
    parser.add_argument("--source", required=True)
    parser.add_argument("--backup")
    parser.add_argument("--output", required=True)
    parser.add_argument("--report", required=True)
    parser.add_argument("--folder-name", choices=["sku", "sku+product"], default="sku+product")
    parser.add_argument("--collision-mode", choices=["skip", "suffix-nr"], default="suffix-nr")
    parser.add_argument("--dry-run", action="store_true")
    args = parser.parse_args()

    for p in [args.excel, args.source]:
        if not os.path.exists(p):
            raise SystemExit(f"Missing required path: {p}")

    if not args.dry_run:
        for p in [args.output, args.report]:
            if os.path.exists(p):
                raise SystemExit(f"Output already exists: {p}")
        if args.backup and os.path.exists(args.backup):
            raise SystemExit(f"Output already exists: {args.backup}")

    mapping = read_xlsx_mapping(args.excel)

    src_files = list_files(args.source)

    if args.backup and not args.dry_run:
        shutil.copytree(args.source, args.backup)
        backup_files = list_files(args.backup)
        if src_files != backup_files:
            raise SystemExit("Backup verification failed: source and backup file lists differ")
    else:
        backup_files = src_files

    output_sku_root = os.path.join(args.output, "SKU")
    if not args.dry_run:
        os.makedirs(output_sku_root, exist_ok=True)

    records = []
    stats = Counter()

    for rel in backup_files:
        filename = os.path.basename(rel)
        nr, variant = parse_nr_from_filename(filename)

        source_path = os.path.join(args.source, rel)
        backup_path = os.path.join(args.backup, rel) if args.backup else ""

        if nr is None:
            stats["skipped_non_numeric_name"] += 1
            records.append({
                "source": source_path,
                "backup_path": backup_path,
                "target_path": "",
                "nr": "",
                "sku": "",
                "art_nr": "",
                "status": "skipped",
                "error": "non-numeric filename",
            })
            continue

        meta = mapping.get(nr)
        if not meta:
            stats["skipped_missing_mapping"] += 1
            records.append({
                "source": source_path,
                "backup_path": backup_path,
                "target_path": "",
                "nr": nr,
                "sku": "",
                "art_nr": "",
                "status": "skipped",
                "error": "missing Nr->SKU/Art-Nr mapping",
            })
            continue

        sku = meta["sku"]
        art_nr = meta["art_nr"]
        product_name = sanitize_name(meta["product_name"])

        folder_name = sku if args.folder_name == "sku" else f"{sku} {product_name}"
        ext = os.path.splitext(filename)[1]

        target_dir = os.path.join(output_sku_root, folder_name)
        target_name = f"{art_nr}-{variant}{ext}" if variant else f"{art_nr}{ext}"
        target_path = os.path.join(target_dir, target_name)

        if args.dry_run:
            status = "planned"
            error = ""
        else:
            os.makedirs(target_dir, exist_ok=True)
            src_read_path = backup_path or source_path
            if os.path.exists(target_path):
                if sha256(src_read_path) == sha256(target_path):
                    status = "unchanged"
                    error = ""
                elif args.collision_mode == "suffix-nr":
                    target_name = f"{art_nr}_{nr}{ext}"
                    target_path = os.path.join(target_dir, target_name)
                    if os.path.exists(target_path):
                        status = "skipped"
                        error = "suffix target already exists"
                    else:
                        shutil.copy2(src_read_path, target_path)
                        status = "done"
                        error = "renamed with suffix to avoid Art-Nr collision"
                else:
                    status = "skipped"
                    error = "target exists with different content"
            else:
                shutil.copy2(src_read_path, target_path)
                status = "done"
                error = ""

        stats[status] += 1
        records.append({
            "source": source_path,
            "backup_path": backup_path,
            "target_path": target_path,
            "nr": nr,
            "sku": sku,
            "art_nr": art_nr,
            "status": status,
            "error": error,
        })

    if not args.dry_run:
        os.makedirs(os.path.dirname(args.report) or ".", exist_ok=True)
        fields = ["source", "backup_path", "target_path", "nr", "sku", "art_nr", "status", "error"]
        with open(args.report, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            w.writeheader()
            w.writerows(records)

    print("mapping_count=", len(mapping))
    print("source_count=", len(src_files))
    print("stats=", dict(stats))
    if args.dry_run:
        print("dry_run= True")
    else:
        if args.backup:
            print("backup=", args.backup)
        print("output=", args.output)
        print("report=", args.report)


if __name__ == "__main__":
    main()
