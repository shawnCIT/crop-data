# Crop data (California)

The main source of crop coefficient, irrigation system and soil texture data used by the
[MAGSA ET map](https://magsa-et-map.vercel.app), the irrigation Checkbook workbooks and related tools.

| File | What it is | Edit? |
|---|---|---|
| `crops_california.xlsx` | **Working table.** Crops, stage dates, Kc, root depth, p / MAD, DWR crop-map codes, sources. One row per crop with a permanent Crop ID. | **Yes — the only place to edit crop data** |
| `irrigation_systems.xlsx` | Irrigation systems: application efficiency (with the UC ANR Pub. 8293 range), typical wetted area and longest interval. Border / flood and furrow are separate. | **Yes** |
| `soil_textures.xlsx` | Soil texture classes: saturation, field capacity, permanent wilting point (vol %); available water (in/ft) is calculated. Used by the Checkbooks; the map uses SSURGO soils. | **Yes** |
| `reference_fao56_2025.xlsx` | FAO-56 Revision 1 (2025) Tables 6.1–6.4 (Kc), 6.10–6.12 (temperatures and growing degree days) and 8.1–8.4 (p), in FAO's own form with printed and PDF page numbers. **Reference only**: nothing reads it except the comparison report. | Only to fix a transcription error |
| `dist/crops_california.json` / `.csv` | Published copy of the working table, written by the GitHub job. | No (generated) |
| `dist/irrigation_systems.json` / `.csv`, `dist/soil_textures.json` / `.csv` | Published copies of the irrigation and soil tables. | No (generated) |
| `dist/fao_comparison.md` | Our Kc beside the linked FAO-56 row, with differences flagged. | No (generated) |

## Updating a table

The same steps work for all three workbooks; each has its own **Version** sheet.

1. Download the workbook (e.g. `crops_california.xlsx`), edit its data sheet, and add a line to the **Version** sheet
   (higher version number, date, one-line description).
2. Upload it here: **Add file → Upload files**, keep the file name, **Commit changes**.
3. The *Check and publish crop table* job (Actions tab) checks every row. If it passes, `dist/` is updated
   within a minute or two; if not, nothing is published and the job log lists the rows to fix.

The check rejects: missing or malformed Crop IDs, duplicate crops or IDs, bad MM-DD dates or dates that do not
run forward, Kc outside 0–1.6, p / MAD outside 0.05–0.95, a DWR code used by two crops, an FAO-56 ref that does
not exist, and a change to crop values without a new version line.

## Using the published table

- JSON: `https://raw.githubusercontent.com/shawnCIT/crop-data/main/dist/crops_california.json`
- CSV: `https://raw.githubusercontent.com/shawnCIT/crop-data/main/dist/crops_california.csv`

The JSON is `{version, date, change, source, crops: [...]}`. Look crops up by `id`, not by name.
The MAGSA map refreshes its copy on its daily data run.

## Notes

- FAO-56 Kc values are for the standard sub-humid climate (RHmin ≈ 45 %, u2 ≈ 2 m/s). The Checkbooks and the map use
  the working-table values without FAO's climate adjustment.
- Source of the reference values: Pereira, L.S., Allen, R.G., et al. (2025). *Crop evapotranspiration — Guidelines for
  computing crop water requirements*. FAO Irrigation and Drainage Paper 56, Rev. 1. FAO, Rome. The publication itself
  is not stored here.
