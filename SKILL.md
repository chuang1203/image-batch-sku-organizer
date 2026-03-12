---
name: image-batch-sku-organizer
description: Organize product image batches using an Excel index where image filenames are numeric sequence IDs (Nr.). Use when you need to (1) map Nr. to SKU and Art-Nr. from Excel, (2) copy images into renamed SKU folders without changing the source folder, and (3) optionally append Product Name to SKU folder names for repeated fashion/ecommerce catalog batches.
---

# Image Batch SKU Organizer

Run the bundled script to copy images into a new organized folder without modifying original files.

## Inputs

- Excel `.xlsx` with sheet `All` and columns:
  - `A` = `Nr.`
  - `D` = `SKU` (fallback: `P`)
  - `E` = `Art- Nr.`
  - `F` = `Product Name` (optional, used for folder suffix)
- Source image directory with numeric filenames such as `1.png`, `121 .png`.

## Run

```bash
python3 scripts/organize_batch.py \
  --excel "/abs/path/index.xlsx" \
  --source "/abs/path/平铺" \
  --output "/abs/path/平铺_SKU_ArtNr" \
  --report "/abs/path/move_report.csv" \
  --folder-name "sku+product"
```

Optional backup:

```bash
python3 scripts/organize_batch.py \
  --excel "/abs/path/index.xlsx" \
  --source "/abs/path/平铺" \
  --backup "/abs/path/平铺_备份原图" \
  --output "/abs/path/平铺_SKU_ArtNr" \
  --report "/abs/path/move_report.csv" \
  --folder-name "sku+product"
```

`--folder-name` options:
- `sku`: folder is `SKU`
- `sku+product`: folder is `SKU Product Name`

## Behavior

- Build mapping from Excel rows.
- Create output at `<output>/SKU/<folder>/<Art-Nr>.<ext>`.
- Copy files into the output while leaving source files untouched.
- If `--backup` is provided, copy source to backup first and validate the backup file count equals source count (excluding `.DS_Store`).
- Handle numeric filenames with surrounding spaces.
- Do not overwrite different existing files.
  - If collision occurs and `--collision-mode suffix-nr` is used, write `<Art-Nr>_<Nr>.<ext>`.
  - Otherwise, mark as skipped in report.
- Write CSV report with:
  - `source,backup_path,target_path,nr,sku,art_nr,status,error`

## Recommended defaults

- Keep source untouched.
- Skip `--backup` unless you explicitly need a second copy of the raw folder.
- Use `--folder-name sku+product`.
- Use `--collision-mode suffix-nr` for accessory SKUs where Art-Nr may repeat.
