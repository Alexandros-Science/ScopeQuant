# ScopeQuant

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25547558.svg)](https://doi.org/10.5281/zenodo.25547558)

Batch image-quantification workflow for microscopy, made of two components that work together:

1. **`ScopeQuant_Workflow.ijm`** (v1.0.3) — an extensible ImageJ (Fiji) macro pipeline that performs batch pre-processing and quantification of microscopy images, with settings persistence and automatic archiving of previous runs (pre-processing modes).
2. **`ScopeQuant_Summary.bas`** (v1.0.1) — an Excel VBA macro that scans one or more result folders, detects which data types are present, and consolidates everything into one consolidated Excel file (Summary + detail sheets) with optional zip archiving.

Originally developed for autophagosome quantification (Weka-based object detection inside manually drawn cell ROIs), the workflow is generic: any "objects inside ROIs" analysis can be run by training your own model.

## Quick start

1. Install Fiji and the required plugins (see the [installation guide](docs/INSTALL.md)).
2. Run `ScopeQuant_Workflow.ijm` in Fiji (`Plugins > Macros > Run...`), pick a pre-processing step, a quantification step and your folders.
3. On Windows, import `ScopeQuant_Summary.bas` into a macro-enabled workbook and run `ScopeQuant_Summary` to gather all outputs into one Excel file.
4. All modes and outputs are detailed in the [user guide](docs/USER_GUIDE.md).

## Workflow overview

```mermaid
flowchart LR
    A["Input folder<br/>CZI · ND · LIF · TIFF"] --> B{"Workflow settings"}
    B -->|"Manual ROI Drawing"| C["Batch user-drawn ROIs<br/>per-channel exports"]
    B -->|"Weka training"| D["Annotate + train a model<br/>model/data pair"]
    B -->|"Image review"| E["Metadata + B/C capture"]
    B -->|"None"| F["Use folder as-is"]
    C --> G["Output / working folder"]
    D --> G
    E --> G
    F --> G
    G --> H{"Quantification"}
    H -->|"Weka segmentation"| I["Objects per ROI<br/>threshold + particles"]
    H -->|"Weka 3D_alpha"| J["3D objects<br/>volumes + distances"]
    H -->|"Size measurement"| K["Segmented Line lengths"]
    H -->|"None"| L["Pre-processing only"]
    I --> M["Excel tables<br/>per image + global recap"]
    J --> M
    K --> M
    M --> N["ScopeQuant_Summary<br/>consolidated Excel summary"]
```

## Getting the tool (no GitHub account needed)

You do **not** need git or a GitHub account to use this workflow:

1. Open the **Releases** page of this repository (right-hand sidebar of the repository page).
2. Open the latest release and download the zip file attached under **Assets**.
3. Unzip it anywhere on your computer and follow the [installation guide](docs/INSTALL.md).

No release published yet? Use the green **Code** button at the top of the repository page, then **Download ZIP**.

To receive updates: come back to the **Releases** page from time to time, or click **Watch** (top-right) to be notified of new releases.

## ScopeQuant_Workflow features

- **Pre-processing (one choice per run):** `Manual ROI Drawing` (batch user-drawn ROIs), `Weka training` (annotate images and train a classifier), `Image review` (microscope metadata extraction + brightness/contrast capture), `None`.
- **Quantification (one choice per run):** `Weka segmentation` (2D object detection per ROI, selectable probability-map slice, auto or manual threshold, Analyze Particles), `Weka 3D_alpha` (3D objects, volumes and nearest-neighbour distances), `Size measurement (manual)` (traced Segmented Lines), `None`.
- Batch processing of whole folders via Bio-Formats: CZI (ZEN), ND (MetaMorph), LIF (Leica) and common image formats, multi-series acquisitions supported.
- **Saved settings**: the full configuration is proposed for reuse at startup (with a detail view), with automatic backup of the previous settings file.
- **Automatic archiving**: outputs of previous runs found in the output folder are moved to `Previous_runs/Run_<timestamp>/` — nothing is ever deleted, and each run starts on a clean folder.
- Extensible design: adding a new pre-processing or quantification method only requires extending one dropdown entry and adding its code block.

## ScopeQuant_Summary features

```mermaid
flowchart LR
    A["Select result folders<br/>(one or more)"] --> B{"Detected data<br/>(all optional)"}
    B --> C["Weka 2D / 3D<br/>GlobalTable.xlsx"]
    B --> D["Manual ROI Drawing<br/>table.xlsx"]
    B --> E["Size measurement<br/>Measurements_Recap.xlsx"]
    B --> F["Image review<br/>Observations + B/C"]
    C --> G["Parameters sheet<br/>columns · detail sheets<br/>· templates"]
    D --> G
    E --> G
    F --> G
    G --> H["Excel summary<br/>GlobalResultsTable_(date).xlsx"]
    H --> I["Optional zip archive<br/>of each raw-data folder"]
```

- Multi-folder selection; each folder is scanned and **only the data types actually present are used** (Weka 2D, Weka 3D, Manual ROI Drawing, Size measurement, Image review — all optional).
- Configurable **Parameters sheet**: choose summary columns (include + order), detail sheets, Total/Average rows, and dynamic columns computed from any source column.
- Parameter **templates** can be saved and reloaded.
- Optional per-folder **zip archiving** of the raw results.
- Reads both current English output names and legacy French ones (pre-version).

## Requirements

- **Windows** (the Excel part, and convenience features of the Image review mode, rely on Windows/Excel automation).
- [Fiji](https://fiji.sc) with Bio-Formats (bundled), **Trainable Weka Segmentation** and the **Read and Write Excel** plugin (used for all `.xlsx` exports).
- Microsoft Excel with macros enabled (`.xlsm`), for the summary macro.

## Documentation

- [Installation](docs/INSTALL.md)
- [User guide](docs/USER_GUIDE.md)

## Status

Tested environment: **Windows**, ImageJ 1.54p (Java 1.8.0_322, 64-bit).

Validated by the author's tests (December 2026): Manual ROI Drawing, Weka 2D segmentation, Weka training, Image review on CZI files, settings save/load, English UI.

ScopeQuant v1.0.3 replaces the internal versions used during method development, with identical quantification algorithms (differences limited to dialog interface and output file naming).

**Reproducibility note:** object counts can vary by a few detections between ImageJ/Fiji versions (tested between ImageJ 1.54f of 2023-08-01 and the latest 1.54p, updated 2026-12-16): the automatic threshold step (Intermodes) applied to the probability map can yield a slightly different threshold value between versions, which changes the binary mask. For longitudinal studies, keep the same version as the documented one (ImageJ 1.54p).

Not yet validated on real runs: automatic archiving, the Size measurement integration, Image review on ND/LIF files (on LIF, not all acquisition metadata is detected).

**Alpha:** the `Weka 3D` quantification mode has never been tested end to end.

## References

ScopeQuant relies on [Trainable Weka Segmentation](https://doi.org/10.1093/bioinformatics/btx180) for pixel classification, and was developed and validated in the context of autophagy research:

- Arganda-Carreras I, Kaynig V, Rueden C, Eliceiri KW, Schindelin J, Cardona A, Seung HS. Trainable Weka Segmentation: a machine learning tool for microscopy pixel classification. *Bioinformatics*. 2017;33(15):2424–2426. [doi:10.1093/bioinformatics/btx180](https://doi.org/10.1093/bioinformatics/btx180)
- Pouget A, Meire V, Largeau C, Boulogne C, Roelens B, Zea DJ, Lefebvre C, Legouis R, Culetto E. PDZD-8 interacts with LGG-2/LC3 to promote autolysosome formation. *bioRxiv*. 2026. [doi:10.64898/2026.01.26.701500](https://www.biorxiv.org/content/10.64898/2026.01.26.701500v1)

## Citation

If you use this workflow in your research, please cite it. The repository metadata is in [`CITATION.cff`](CITATION.cff).

> **Pouget A.** ScopeQuant v1.0.3 [Computer software]. Zenodo; 2026. [doi:10.5281/zenodo.25547559](https://doi.org/10.5281/zenodo.25547559)

- **DOI of this release (v1.0.3):** [10.5281/zenodo.25547559](https://doi.org/10.5281/zenodo.25547559) — cite this one when your results were produced with a specific version
- **Concept DOI (resolves to the latest version):** [10.5281/zenodo.25547558](https://doi.org/10.5281/zenodo.25547558) — cite this one to reference the software as a whole

## License

Released under the [Apache License 2.0](LICENSE).

Copyright 2026 Alexandre Pouget. See the LICENSE file for details.
