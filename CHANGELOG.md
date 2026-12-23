# Changelog

All notable changes to this project are documented in this file.

## [1.0.3] - 2026-12-22

### Added

- `ScopeQuant_Summary.bas` (v1.0.1): per-cell differentiation of the Weka quantification in the **Summary** sheet, driven by the `Manual ROI` column of the GlobalTable. New fixed `Manual ROI` column: image rows are labelled `All ROI` (several traced cells) or with the cell number (single cell), and multi-cell images get one ventilation row per cell with its own Number of Objects, Objects Total/Mean Area, Objects Mean/Min/Max Intensity, cell area and density. The Sum (formerly Total) and Mean (formerly Average) rows ignore the ventilation rows (no double counting) and skip the Manual ROI, Objects Mean/Min/Max Intensity and Thr Min/Max columns. Column labels renamed for versatility: "Number of autophagosomes" is now "Number of Objects" and the density column reads "Objects per 1000 µm²" (broken "µm²" encoding of v1.0 also repaired; the .bas is delivered in Windows-1252, the encoding expected by the VBA editor).
- `ScopeQuant_Workflow.ijm`: multi-cell support for the Manual ROI Drawing + Weka segmentation workflow. The Clear Outside of the probability map now applies the **union of all the traced ROIs** of the zip (several cells can be traced on one image), and each detected object is attributed to its traced cell via a new **`Manual ROI` column** (index of the traced cell, `0` = no traced ROI) in `Results_ROI_<base>.xlsx` and `GlobalTable.xlsx`. An object spanning two cells is attributed to the cell containing most of it.

### Fixed

- The traced cell ROIs stayed in the ROI manager during Analyze Particles and were **counted as objects** (inflating the count and adding a cell-sized row to the Excel tables) whenever a ROI zip was applied. The manager is now purged before Analyze Particles.
- The Manual ROI Drawing ROI zip was saved only in the first saved channel folder: transferring any other channel carried no ROI zip, so no ROI was applied to that channel. The zip is now saved in **every saved channel folder**.
- Automatic archival: channel images transferred to the output root by a previous run (`<X>_<Channel>.tif` with a sibling `<X>_ManualROIDrawing.zip`) are now archived with the other outputs when a new pre-processing run starts. User-placed images (without a ROI zip) stay untouched, and the transfer copies are traced in the Log (`Archived (previous transfer copy): ...`).

### Compatibility

- No settings change: v1.0.0/v1.0.1/v1.0.2 settings files remain valid. Excel outputs gain one column (`Manual ROI`), placed after `Roi`.

## [1.0.2] - 2026-12-22

### Fixed

- `ScopeQuant_Workflow.ijm`: the Manual ROI Drawing ROI zip was never found by the Weka segmentation quantification. The zip is saved under the original image name (`<base>_ManualROIDrawing.zip`) while the transferred channel image carries a channel suffix (`<base>_<Channel>.tif`), so the Clear Outside of the probability map was silently skipped and objects were quantified outside the traced ROI. The zip lookup now falls back to a prefix match (any `<X>_ManualROIDrawing.zip` whose image base starts with `X_`); existing channel folders and zips work unchanged, and the match is traced in the Log.

### Compatibility

- No settings change: v1.0.0/v1.0.1 settings files remain valid.

## [1.0.1] - 2026-12-20

### Added

- `ScopeQuant_Workflow.ijm`: new **"Probability map slice to quantify"** option in the Weka segmentation dialog (with the matching `weka_slice` settings key). The class order of the Trainable Weka Segmentation probability map stack depends on the trained model, so the slice carrying the class of interest is not always the first one; it is now selectable (default `1`, previous behaviour). The slice in use is traced in the Log and validated against the number of probability slices.

### Compatibility

- Settings files saved by v1.0.0 remain valid: a missing `weka_slice` key is read as `1`.
- This release replaces the internal versions used during method development, with identical quantification algorithms (differences limited to dialog interface and output file naming).

## [1.0.0] - 2026-12-17

### Added

- Initial public release of the batch quantification workflow for microscopy images.
- `ScopeQuant_Workflow.ijm` (ImageJ/Fiji): extensible pipeline with one pre-processing step (`Manual ROI Drawing`, `Weka training`, `Image review`, `None`) and one quantification step (`Weka segmentation`, `Weka 3D`, `Size measurement`, `None`); Bio-Formats batch import (CZI, ND, LIF, multi-series); saved settings with automatic backup and configurable location; automatic archiving of previous run outputs (`Previous_runs/`); settings template (`settings_template.txt`).
- `ScopeQuant_Summary.bas` (Excel VBA): detects the data types present in the selected folders (Weka 2D, Weka 3D, Manual ROI Drawing, Size measurement, Image review, all optional), generates a Summary workbook with detail sheets, Total/Average rows, dynamic columns, parameter templates, and optional per-folder zip archiving.
- Documentation: installation guide, usage guide, output conventions.

_Internal lineage, kept for reference (no public release before v1.0.0): ScopeQuant Workflow v1.0 was developed internally as Macro_workflow_auto v1.7.2 (merging the Manual ROI Drawing macro v7.16, the Weka segmentation macro v5.3 and the size measurement macro v1.1); ScopeQuant Summary v1.0 continues the internal v4.x MEP_des_resultats lineage (RUN_Data_Summary_Macro v1.0)._
