# Changelog

All notable changes to this project are documented in this file.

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
