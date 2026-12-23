# User Guide

## Part 1 — ImageJ Workflow macro (`ScopeQuant_Workflow.ijm` v1.0.3)

![ScopeQuant Workflow overview](images/workflow_overview.svg)

*The overall flow of a run: one pre-processing step and one quantification step, whose Excel tables feed the ScopeQuant_Summary macro.*

![The real dialogs of a complete run](images/workflow_dialogs.svg)

*The real dialogs, in run order (here: Manual ROI Drawing pre-processing, then Weka segmentation quantification, ending with the workflow recap).*

### Startup sequence

1. Run the macro in Fiji (`Plugins > Macros > Run...`).
2. If a settings file exists, a dialog offers to **reuse it** (all values are displayed), **choose another settings file**, or start with fresh settings.
3. Outputs of previous runs found in the output folder are **automatically moved** to `Previous_runs/Run_<yyyy-mm-dd_hhmmss>/` (a sibling folder of the output). Nothing is deleted; each run starts on a clean folder.

### Workflow settings

One choice per step, extensible:

| Step | Options |
|---|---|
| Pre-processing | `Manual ROI Drawing` / `Weka training` / `Image review` / `None` |
| Quantification | `Weka segmentation` / `Weka 3D_alpha` / `Size measurement (manual)` / `None` |

Folder behaviour:

- Pre-processing modes ask for an **Input** folder (raw images) and an **Output** folder.
- Quantification uses a **single working folder**: when pre-processing is `None`, the images to quantify must already be in it (no copy is made, so raw images and outputs are never mixed up); in this mode nothing is ever moved, previous outputs stay in place.

### Suggested folder organization

A simple organization keeps raw images, models and results separated. **The names below are just an example** — the macros never require any specific folder or structure:

```
Experiment name/
├── Input/        raw microscope images (CZI, ND, LIF)
├── Work/         working folder: images to quantify + pipeline outputs
├── Model/        Weka pairs, one subfolder per pair:
│   └── Pair1/    classifier.model + data.arff
└── Result/       consolidated Excel summary + archives (optional)
```

`Input` is the INPUT folder asked by the pre-processing modes, `Work` is the OUTPUT folder (or the single working folder of `None` mode), `Model` is the Weka folder picked by the quantification, and `Result` is where you save the consolidated Excel summary and your archives. Three points worth knowing:

- **Work on a copy of your data.** The working folder is reused between runs: when a new run starts with a pre-processing mode, the outputs of the previous run are automatically MOVED to `Previous_runs/Run_<timestamp>/` (a sibling of the working folder). Nothing is ever deleted and the raw images to quantify are never touched, but the content of the folder changes from run to run — keep your originals safe in `Input`. With `None` pre-processing, the working folder is used as-is and nothing is moved.
- **Name the parent folder after your experiment** (or your condition): the name of each folder you later select in ScopeQuant_Summary is written to the `Input_folder` column of the Excel summary and of the detail sheets, which keeps the consolidated results readable.
- After a typical `Manual ROI Drawing` + `Weka segmentation` run and the Excel summary, the same organization looks like this:

```
Experiment name/
├── Input/                                       raw images (never modified)
├── Work/
│   ├── image-001_EGFP.tif                       image transferred for quantification
│   ├── image-001_EGFP_ResultRoiIn.tif           segmentation overlays
│   ├── image-001_EGFP_ResultRoiOut.tif
│   ├── image-001_EGFP_CountSummary.tif
│   ├── image-001_EGFP_Probability maps.tif
│   ├── Results_ROI_image-001_EGFP.xlsx           per-image table
│   ├── ManualROIDrawing_EGFP/                   per-channel cutouts + table.xlsx
│   ├── table.xlsx                               pre-processing recap
│   └── GlobalTable.xlsx                          quantification recap
├── Model/                                       Weka pairs (unchanged)
├── Previous_runs/                               outputs of the previous runs
│   └── Run_2026-12-17_101530/
└── Result/
    ├── GlobalResultsTable_<date>.xlsx           consolidated Excel summary
    └── Work_<date>.zip                          archive of the Work folder
```

### Mode overview

- **Manual ROI Drawing**: for each image, draw the ROIs (objects) on the channel of your choice; every channel has its ROI measured. Outputs: `ManualROIDrawing_<Channel>/` subfolders with `Base_<Channel>.tif` images, ROI archives `*_ManualROIDrawing.zip` (saved in every channel folder since v1.0.3, so any transferred channel carries its ROI), per-channel `table.xlsx` and a root recap `table.xlsx`. Several cells can be traced on one image: the Weka quantification applies the union of all the traced ROIs and attributes each detected object to its cell (the `Manual ROI` Excel column).
   ![Manual ROI Drawing flow](images/manual_roi_drawing.svg)
   *Manual ROI Drawing: draw the ROIs on each image; every channel is exported per ROI.*
- **Weka training**: opens each image of a chosen folder in the Trainable Weka GUI; you annotate, then the macro saves a model/data pair (`classifier.model` + `data.arff` in a subfolder named after the pair). Training is validated by observation and cross-validation, launched in the Weka Explorer.
   ![Weka training flow](images/weka_training.svg)
   *Weka training: annotate in Trainable Weka, save a model/data pair, validate in the Weka Explorer.*
- **Image review**: opens each image so you can adjust display; extracts microscope metadata (device, objective, channels, exposure, intensity; calibrated on ZEN/CZI, MetaMorph/ND and Leica/LIF) into `ImageReview_Observations.xlsx`, where you can write your observations, and captures the brightness/contrast used for your image into `ImageReview_BC.xlsx` (warning: keep every image open — the B/C values are saved only after all images have been reviewed and you click the final OK; the last brightness/contrast values set on each image are the ones saved, and there is no need to click Apply).
   ![Image review flow](images/image_review.svg)
   *Image review: adjust each image; metadata, observations and brightness/contrast are written to two Excel files.*
- **Weka segmentation (2D)**: choose a model/data **pair** (each subfolder of the Weka folder must contain one `.model` and one `.arff`), the **probability map slice** carrying the class of interest (the class order depends on the trained model; check a saved `<base>_Probability maps.tif` or the TWS window if unsure), threshold mode (auto with method, or manual per image), Analyze Particles (min/max size and circularity) and display. Outputs: per-image `Results_ROI_<base>.xlsx` (File, Roi, Manual ROI, Area, Mean, Min, Max, threshold and Weka info), a batch recap `GlobalTable.xlsx` (same columns), and for each image: `<base>_Probability maps.tif` (the segmentation result), `<base>_ResultRoiIn.tif` (original image with the ROIs in yellow and their number), `<base>_ResultRoiOut.tif` (original image with the ROIs in yellow, without numbers) and `<base>_CountSummary.tif` (the ROIs drawn in white).
   ![Weka segmentation flow](images/weka_segmentation.svg)
   *Weka segmentation (2D): threshold + Analyze Particles on each ROI; per-image and batch Excel tables.*
- **Weka 3D_alpha**: 3D object segmentation and measurements (volume, nearest-neighbour distances) into `GlobalTable3D.xlsx` and per-image CSV/ZIP outputs. **Alpha status, not yet validated.**
- **Size measurement (manual)**: trace a Segmented Line on each image; outputs per-image `Measurements_<image>.xlsx` and a recap `Measurements_Recap.xlsx` (File, Roi, Length, Unit).
   ![Size measurement flow](images/size_measurement.svg)
   *Size measurement: trace Segmented Lines on each image; lengths are exported to Excel.*

### Saved settings

- Settings are written to `ScopeQuant_settings.txt` at the end of each run (a backup `_backup.txt` of the previous file is kept).
- Location priority: the `settingsLocation` constant at the top of the macro, then a pointer file in your home directory, then the home directory by default. The path used is traced in the Log.
- A documented example of the settings file is provided at the repository root: `settings_template.txt`.
- Dialogs that depend on the images themselves (channel selection, ROI drawing, manual thresholds) are never restored.

## Part 2 — Excel Summary macro (`ScopeQuant_Summary` v1.0.1)

![Excel summary flow](images/excel_summary.svg)
*ScopeQuant_Summary: select folders; the data detected in them drives the Parameters sheet and the Excel summary.*

![The real dialogs of ScopeQuant_Summary](images/summary_dialogs.svg)

*The real dialogs of ScopeQuant_Summary, from the launch button to the consolidated Summary workbook (a second run reuses the Parameters sheet; step 9 only appears if you answer No at step 8).*

1. In the Excel file that contains the module, run `ScopeQuant_Summary` (`Alt+F8` or your ribbon button).
2. Select one or more **result folders** (Cancel to stop adding). Each folder is scanned for:
   - Weka 2D (`GlobalTable.xlsx`), Weka 3D (`GlobalTable3D.xlsx`), Manual ROI Drawing (`table.xlsx`, recursive), Size measurement (`Measurements_Recap.xlsx`), Image review (`ImageReview_Observations.xlsx` + `ImageReview_BC.xlsx`). Legacy French filenames are read as a fallback.
   - `Previous_runs` folders are excluded from the recursive scans.
3. Configure the **Parameters** sheet:
   - Summary columns to include and their order (catalogue of computed metrics, plus dynamic columns such as `Weka: <column name>` with optional `(sum)`, `(first)`, `(min)`, `(max)` modifiers).
   - Detail sheets per data type, Total/Average rows, Input_folder cell merging.
4. The macro generates `GlobalResultsTable_<yyyy-mm-dd~hhmm>.xlsx` with a **Summary** sheet, optional detail sheets (filterable), and proposes a **zip archive** of each raw-data folder, launched directly (no command window, no temporary files). When the Weka GlobalTable carries a `Manual ROI` column, the Summary adds a fixed `Manual ROI` column: image rows are labelled `All ROI` (several traced cells) or with the cell number (single cell), and multi-cell images get one extra row per cell with its own objects, areas, intensity and density (the Sum/Mean synthesis rows ignore these ventilation rows and skip the Manual ROI, intensity and threshold columns).
5. Save your configuration as a **template** to reload it later.

Notes: French answers `Oui`/`Non` are still accepted in dialogs; the `Parameters` sheet lives in the Excel file that contains the VBA module.

## Known limitations

- **Reproducibility**: object counts can vary by a few detections between ImageJ/Fiji versions: the automatic threshold step applied to the probability map (Intermodes) can yield a slightly different threshold value between versions, which changes the binary mask (`Analyze Particles` gives identical results on the same mask). Tested between ImageJ 1.54f of 2023-08-01 and the latest 1.54p, updated 2026-12-16. For longitudinal studies, keep the same version as the documented one (see `INSTALL.md`, ImageJ 1.54p).
- The workflow targets **Windows**: automatic opening of the observations Excel file and the zip archiving rely on Windows tools.
- **Image review on LIF files**: not all acquisition metadata is detected.
- **Antivirus**: the zip archiving launches standard Windows tools directly from Excel; some antiviruses may flag this as suspicious. This is a false positive — add an exclusion for Excel or the file, or compress the folder manually.
- In `None` pre-processing mode there is no automatic archiving: re-running the same quantification replaces its outputs in place (the workflow never re-processes its own output images), without `Previous_runs` history.
- A results file left open in Excel cannot be archived or moved: the macro skips it and prints a warning.
- `Weka 3D` is alpha and has never been run end to end; the Size measurement integration and Image review on ND/LIF files are not yet validated on real data.
- Weka models are 2D: they cannot be reused for the 3D mode.
