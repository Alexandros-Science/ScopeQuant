# Installation

## 1. ImageJ/Fiji and required plugins

This workflow has been tested on **Windows only**, with **ImageJ 1.54p (Java 1.8.0_322, 64-bit)**.

**Shortcut**: if you received a package that already contains a pre-configured ImageJ folder, unzip it and run `ImageJ-win64.exe` — the required plugins are already installed and you can skip to section 2.

1. Install [Fiji](https://fiji.sc) (or ImageJ 1.54p). Windows is required for the Excel part.
2. Check that the following are available in your installation:
   - **Bio-Formats** — bundled with Fiji (needed for CZI, ND, LIF and other microscope formats).
   - **Trainable Weka Segmentation** — `Plugins > Segmentation > Trainable Weka Segmentation` (bundled with Fiji).
   - **Read and Write Excel** plugin — used by the macro for every `.xlsx` export. If missing, install it through the Fiji Updater (`Help > Update...`) or from the ImageJ plugin collection.

## 2. Install the ImageJ Workflow macro

Either option works:

- **Simple**: `Plugins > Macros > Run...` and select `ScopeQuant_Workflow.ijm`.
- **Permanent**: copy `ScopeQuant_Workflow.ijm` into the `macros/toolsets/` folder of your Fiji installation; it then appears under the `>>` button of the Fiji toolbar.

## 3. Install the Excel Summary macro

1. Open (or create) a macro-enabled workbook, e.g. `ScopeQuant_Summary.xlsm`. Macros must be enabled.

   If your package already contains `ScopeQuant_Summary.xlsm`, the module is already imported: open it and go directly to step 4.

2. Press `Alt+F11` to open the VBA editor.
3. `File > Import File...` and select `ScopeQuant_Summary.bas`. This creates the module `ScopeQuant_Summary`.

   Note: if you copy-paste the code into a module instead of importing the file, do **not** paste the first line (`Attribute VB_Name = ...`): it is only valid in imported files.

4. Run the macro with `Alt+F8` (`ScopeQuant_Summary`), or add a permanent ribbon button:
   1. `File > Options > Customize Ribbon`.
   2. In the right-hand list (Customize the Ribbon), select the tab that will host the button — or create one with `New Tab` — then click `New Group` (macros can only be added to custom groups).
   3. On the left, in `Choose commands from`, select `Macros`, then select `ScopeQuant_Summary`.
   4. Click `Add` to move it into your group, optionally rename the group and the button (`Rename...`), then `OK`.

## 4. Sanity check

- When the pipeline starts, it writes in the Log the path of the settings file it uses.
- The Excel macro creates (or reuses) its **Parameters** sheet in the Excel file that contains the module.
