// =====================================================================
// ScopeQuant Workflow - v1.0.3
// v1.0.3: (1) Manual ROI Drawing: the ROI zip is now saved in EVERY saved
//         channel folder (transferring any channel carries its ROI);
//         (2) automatic archival also moves the previous-transfer channel
//         images at the output root ("<X>_<Channel>.tif" with a sibling
//         "<X>_ManualROIDrawing.zip"); user-placed images stay untouched;
//         (3) Weka segmentation: the Clear Outside now uses the UNION of all
//         the traced ROIs of the zip (multi-cell images), the traced cell
//         ROIs are purged from the ROI manager before Analyze Particles
//         (they used to be counted as objects), and each detected object
//         gets a new "Manual ROI" Excel column (index of its traced cell,
//         0 = no traced ROI) in Results_ROI_<base>.xlsx and GlobalTable.xlsx.
// v1.0.2: FIX (Manual ROI Drawing + Weka segmentation): the ROI zip used for
//         the Clear Outside of the probability map is saved under the original
//         image name while the transferred image carries a channel suffix
//         ("<base>_<Channel>.tif"), so it was never found and the quantification
//         ran outside the traced ROI. The zip lookup now falls back to a prefix
//         match; existing channel folders work unchanged.
// v1.0.1: NEW "Probability map slice to quantify" option (Weka segmentation
//         dialog + weka_slice settings key): the class order of the TWS
//         probability map stack depends on the trained model, so the slice
//         carrying the class of interest is now selectable (default 1 =
//         previous behaviour; v1.0.0 settings files stay valid).
//
// WORKFLOW (upstream dialog, ONE choice per step, extensible):
//   1. Pre-processing : "Manual ROI Drawing" | "Weka training" |
//                       "Image review" | "None"
//      - Manual ROI Drawing: ROI drawing workflow (channel detection dialog,
//        ROI tracing sessions, per-channel TIFF exports, Excel recap,
//        transfer of the chosen channel to the OUTPUT folder)
//      - Weka training: manual annotation of the INPUT images in the TWS
//        window (per-image waitForUser, data accumulated via saveData +
//        loadData), then final training and save of a model/data PAIR
//        in <chosen folder>/<pair name>/ (directly usable by the
//        "Weka segmentation" quantification). Optional opening of the
//        Weka evaluation tools (cross-validation, confusion matrix).
//      - Image review: opens ALL the images of the INPUT folder (optional
//        autoscale), extracts channel names + acquisition metadata
//        (exact keys calibrated on real CZI/ND/LIF files), builds and
//        OPENS an observation Excel (one row per image x channel, with
//        an Observation column), and after the user's OK captures the
//        Brightness/Contrast of the still-open images into a second
//        Excel (ImageReview_BC.xlsx).
//      - None: NO transfer, the OUTPUT folder is used as it is (put the
//        images to quantify there before running; avoids mixing raw
//        images with the Manual ROI drawing outputs of a previous run)
//   2. Quantification : "Weka segmentation" | "Weka 3D_alpha" |
//                       "Size measurement (manual)" | "None"
//      - Weka: full segmentation block on the images present in the OUTPUT folder
//        (TWS classifier + data, threshold, Analyze Particles, Excel)
//      - Weka 3D_alpha: same Weka classification, then 3D analysis of the
//        probability STACK with the 3D ImageJ Suite: threshold of the whole
//        stack, 3D labelling (3D Simple Segmentation), object measurements
//        (volumes, etc.), N x N distance matrix + nearest neighbour, saved
//        as: <base>_Labels3D.tif (labelled stack), <base>_Measures3D.csv
//        (manager measurements), <base>_Distances3D.csv (distance matrix),
//        <base>_Objects3D.zip (objects for the 3D Manager/viewer),
//        Results_3D_<base>.xlsx (per image) + GlobalTable3D.xlsx (batch).
//        ALPHA: the "3D Simple Segmentation" keywords, the edge-exclusion
//        flags and the probability-stack layout (one z-block per class)
//        are best-effort assumptions, to be confirmed at the first test.
//      - Size measurement (manual): size measurement block integrated
//        (Segmented Line drawing session, calibrated lengths,
//        Measurements_<image>.xlsx + Measurements_Recap.xlsx)
//      - None: no quantification (pre-processing only)
//
// FOLDERS (INPUT and OUTPUT are CHOSEN BY THE USER at startup,
// they replace the hardcoded paths of the previous versions):
//   INPUT  folder  : raw images to process
//                    (previously C:/Repertoire/Image_input/)
//   OUTPUT folder  : working + results: images to quantify, Weka outputs,
//                    table.xlsx + GlobalTable.xlsx, and the
//                    ManualROIDrawing_<Channel>/ subfolders (cutout TIFFs, ROI
//                    zips, per-channel table.xlsx)
//                    (previously C:/Repertoire/Results/)
//   WEKA folder   : chosen by the user at the start of the quantification
//                   step. Expected structure: ONE SUBFOLDER PER PAIR,
//                   each pair subfolder containing one .model (classifier)
//                   and one .arff (training data). The macro lists the
//                   valid pairs and loads both files of the selected pair:
//                   a wrong classifier/data association is impossible.
//
// IMPORTANT: close EXCEL before running the macro, otherwise the files locked
// in Excel cannot be archived and stay in the output folder (duplicates
// possible in this run).
// Requires: Bio-Formats, Trainable Weka Segmentation (any version),
// "Read and Write Excel" plugins.
//
// SAVED SETTINGS: at the end of a run, the macro proposes to save the
// session choices (workflow steps, folders, Weka pair, threshold,
// particles, measurement method) into ScopeQuant_settings.txt.
// Location: user home folder by default; the "Save settings" dialog has
// an editable "Settings file" field to relocate it (remembered in a
// pointer file, no code editing), or the settingsLocation constant
// can force it. Before replacing an existing file, the previous version
// is automatically backed up as *_backup.txt. At the next start, the
// macro proposes to reload the settings WITH their full detail displayed
// in the same dialog (any missing folder or pair falls back to the
// normal interactive dialogs). The steps that depend on the images
// (Manual ROI drawing channel dialog, ROI tracing, manual threshold) are
// never restored and always asked (the purge prompt does not exist anymore:
// previous outputs are archived automatically).
//
// ============================================================
// SHARED FUNCTIONS
// ============================================================

// Filter for files to process: blacklist + WHITELIST of image extensions.
// Files whose extension is not whitelisted are ignored: this protects the
// loops from all companion files (.nd, .lifext, .ovd, index, etc.).
function isNonImage(fileName) {
    lcName = toLowerCase(fileName);
    // blacklist: always excluded, even if the extension looks like an image
    if (endsWith(lcName, ".zip") || endsWith(lcName, ".roi") || endsWith(lcName, ".txt") ||
        endsWith(lcName, ".csv") || endsWith(lcName, ".log") || endsWith(lcName, ".nd") ||
        indexOf(lcName, "lifext") != -1) {
        return true;
    }
    // whitelist: image extensions handled by Bio-Formats
    if (endsWith(lcName, ".czi") || endsWith(lcName, ".lif") || endsWith(lcName, ".nd2") ||
        endsWith(lcName, ".tif") || endsWith(lcName, ".tiff") || endsWith(lcName, ".stk") ||
        endsWith(lcName, ".lsm") || endsWith(lcName, ".oir") || endsWith(lcName, ".oib") ||
        endsWith(lcName, ".zvi") || endsWith(lcName, ".ics") || endsWith(lcName, ".mrxs")) {
        return false;
    }
    return true;   // unknown extension -> ignored
}

// (Manual ROI drawing) Rebuilds the Results table with the requested measurements,
// then exports it with "Read and Write Excel".
// channelName = "" means "all channels".
function exportChannelRecap(channelName, filePath) {
    if (nResults > 0) {
        Table.deleteRows(0, nResults - 1);
    }
    r = 0;
    for (m = 0; m < nbMeas; m++) {
        if (channelName == "" || mChannel[m] == channelName) {
            setResult("File", r, mFile[m]);
            setResult("Channel", r, mChannel[m]);
            setResult("Roi", r, mRoi[m]);
            setResult("Slice", r, mSlice[m]);
            setResult("Area", r, mArea[m]);
            setResult("Mean", r, mMean[m]);
            setResult("Min", r, mMin[m]);
            setResult("Max", r, mMax[m]);
            r = r + 1;
        }
    }
    Table.update;
    if (File.exists(filePath)) {
        if (File.delete(filePath) == 0) {
            print("WARNING: could not delete " + filePath + " (open in Excel?)");
        }
    }
    run("Read and Write Excel", "file=[" + filePath + "]");
    print("Export: " + filePath + " (" + r + " rows)");
}

// (weka) roiManager("Delete") throws "The ROI Manager is empty" when the list
// is empty: check the count first (the list survives window closing)
function clearRoiManager() {
	if (roiManager("count") > 0) {
		roiManager("Deselect");
		roiManager("Delete");
	}
}

// (weka) Version-independent TWS window detection, 3 strategies
function getWekaWindowTitle() {
	// 1) The TWS frame opens in front: read the ACTIVE window title
	title = getInfo("window.title");
	if (startsWith(title, "Trainable Weka Segmentation")) return title;
	// 2) Scan the list of non-image windows
	titles = getList("window.titles");
	for (t = 0; t < lengthOf(titles); t++)
		if (startsWith(titles[t], "Trainable Weka Segmentation")) return titles[t];
	// 3) Scan the list of image windows (just in case)
	titles = getList("image.titles");
	for (t = 0; t < lengthOf(titles); t++)
		if (startsWith(titles[t], "Trainable Weka Segmentation")) return titles[t];
	return "";
}

// (weka) Outputs of the Weka block are written in Results: skip them on re-runs
skipTags = newArray("_Probability maps", "_ResultRoiIn", "_ResultRoiOut", "_CountSummary", "_NoObject", "_RoiSet", "Results_ROI_", "_Labels3D", "_Measures3D", "_Distances3D", "_Objects3D", "Results_3D_");

function isOutput(name) {
	for (s = 0; s < lengthOf(skipTags); s++)
		if (indexOf(name, skipTags[s]) >= 0) return true;
	return false;
}

// (common init) Workflow output detector for the automatic archival:
// matches ONLY the outputs of a previous run - the raw images to
// quantify are NEVER touched (see AUTOMATIC ARCHIVAL in the header)
function isWorkflowOutput(name) {
	if (isOutput(name)) return true;
	lcOut = toLowerCase(name);
	if (lcOut == "globaltable.xlsx" || lcOut == "globaltable3d.xlsx" || lcOut == "table.xlsx") return true;
	if (startsWith(lcOut, "measurements_")) return true;
	if (startsWith(lcOut, "mesures_")) return true;
	if (endsWith(lcOut, "_manualroidrawing.zip")) return true;
	if (startsWith(lcOut, "imagereview_")) return true;
	if (startsWith(lcOut, "manualroidrawing_")) return true;
	return false;
}

// 2-digit zero padding (archive folder timestamp)
function twoDigits(n) {
	if (n < 10) return "0" + n;
	return "" + n;
}

// (weka) "Read and Write Excel" appends to existing files: delete first
function exportResultsTable(path) {
	if (File.exists(path)) File.delete(path);
	run("Read and Write Excel", "no_count_column dataset_label=[Results] file=[" + path + "] sheet=[Results]");
}

// (image review) Reads a per-channel numbered metadata value
// ("key = value" format, key contains 'keyword' and ends with "#<channel>")
// Channel NAME of the kr-th channel of the image "title", from the
// observation rows built during the Image review. The B/C capture uses
// it so that ImageReview_BC.xlsx shows the DETECTED channel names
// instead of the C1..C5 defaults. Fallback "C" + kr if the title is
// not found (e.g. an image opened outside of the review) or if the
// channel has no name.
function revChannelName(title, kr) {
	rowStartRev = -1;
	for (pr = 0; pr < revRows; pr++) {
		if (revFile[pr] == title) {
			rowStartRev = pr;
			break;
		}
	}
	if (rowStartRev == -1) return "C" + kr;
	posRev = rowStartRev + kr - 1;
	if (posRev >= revRows) return "C" + kr;
	if (lengthOf(revChannel[posRev]) == 0) return "C" + kr;
	return revChannel[posRev];
}
function readChannelMeta(infoText, keyword, channelNum) {
	linesM = split(infoText, "\n");
	if (lengthOf(linesM) <= 1) linesM = split(infoText, " \\| ");
	for (jm = 0; jm < lengthOf(linesM); jm++) {
		lineM = linesM[jm];
		eqPosM = indexOf(lineM, " = ");
		if (eqPosM > 0) {
			keyM = trim(substring(lineM, 0, eqPosM));
			valM = trim(substring(lineM, eqPosM + 3, lengthOf(lineM)));
			lkeyM = toLowerCase(keyM);
			if (indexOf(lkeyM, keyword) >= 0) {
				hashPosM = lastIndexOf(keyM, "#");
				if (hashPosM >= 0) {
					if (parseInt(substring(keyM, hashPosM + 1, lengthOf(keyM))) == channelNum) {
						return valM;
					}
				}
			}
		}
	}
	return "";
}

// (image review) Reads the FIRST "key = value" pair whose key
// (lowercase) CONTAINS 'subKey' (lowercase). "" if not found.
function readMetaKey(infoText, subKey) {
	linesL = split(infoText, "\n");
	if (lengthOf(linesL) <= 1) linesL = split(infoText, " \\| ");
	subKeyM = toLowerCase(subKey);
	for (jl = 0; jl < lengthOf(linesL); jl++) {
		lineL = linesL[jl];
		eqPosL = indexOf(lineL, " = ");
		if (eqPosL > 0) {
			if (indexOf(toLowerCase(trim(substring(lineL, 0, eqPosL))), subKeyM) >= 0) {
				return trim(substring(lineL, eqPosL + 3, lengthOf(lineL)));
			}
		}
	}
	return "";
}

// ==================== SIZE MEASUREMENT FUNCTIONS ====================
// (integration of the size measurement block as a quantification block.
//  CODING RULE of that macro: functions only READ globals and return
//  ONE value - writing a global array element or assigning a global
//  from inside a function is not reliable in the ImageJ macro
//  language - all global writes happen in the main program.)

// Startup dialog: measurement method (manual today, automatic via
// segmentation planned later)
function methodDialogMeas() {
	Dialog.create("Size measurement");
	Dialog.addMessage("Batch size measurement.\nSource: the images of the OUTPUT folder\nResults: OUTPUT folder (Measurements_* files).");
	Dialog.addMessage("IMPORTANT: close Excel before running the macro.");
	Dialog.addChoice("Measurement method", measMethods, measMethods[0]);
	Dialog.show();
	return Dialog.getChoice();
}

// File name without extension (split regex: "\\." = literal dot)
function baseNameMeas(fileName) {
	parts = split(fileName, "\\.");
	b = parts[0];
	for (i = 1; i < lengthOf(parts) - 1; i++)
		b = b + "." + parts[i];
	return b;
}

// Drawing session: waitForUser (draw) + modal menu ADD/DELETE/NEXT.
// Only line selections are accepted (5=straight, 6=segmented, 7=freehand)
function tracingSessionMeas(nomImage) {
	done = false;
	while (!done) {
		waitForUser("Draw - " + nomImage, "Draw the measurement line on the object with the SEGMENTED LINE tool (already active),\nthen click OK: the line is added to the ROI Manager.\n\nOne line at a time. You can change channel or slice\nduring the session to see the objects.");
		type = selectionType();
		if (type == 5 || type == 6 || type == 7) {
			if (roiManager("count") < measMaxLines) {
				roiManager("Add");
			} else {
				showMessage("Limit reached", "Maximum number of lines reached for this image (" + measMaxLines + ").");
			}
		} else if (type >= 0) {
			showMessage("Unexpected tool", "The drawn selection is not a line.\nUse the Segmented Line tool (or a straight line) to measure.");
		}
		remaining = true;
		while (remaining) {
			Dialog.create("Next line - " + nomImage);
			Dialog.addMessage("Lines recorded: " + roiManager("count"));
			Dialog.addChoice("Action", newArray("ADD - draw another line", "DELETE - remove the last line", "NEXT - finish this image"), "ADD - draw another line");
			Dialog.show();
			action = Dialog.getChoice();
			if (startsWith(action, "ADD")) {
				remaining = false;
			} else if (startsWith(action, "DELETE")) {
				n = roiManager("count");
				if (n > 0) {
					roiManager("Select", n - 1);
					roiManager("Delete");
				}
			} else {
				remaining = false;
				done = true;
			}
		}
	}
	return roiManager("count");
}

// Measure every ROI, save the ROI zip, export the Excel of the image,
// return the lengths (the main program fills the recap arrays)
function measureAndExportMeas(nomImage, idImg) {
	selectImage(idImg);
	n = roiManager("count");
	getPixelSize(unitL, pwL, phL);
	lengths = newArray(n);
	for (i = 0; i < n; i++) {
		roiManager("Select", i);
		roiManager("Rename", "Line" + (i + 1));
		lengths[i] = activeRoiLengthMeas();
		print("[Measurement] " + nomImage + " - Line" + (i + 1) + ": " + d2s(lengths[i], 3) + " " + unitL);
	}
	// ROI zip of the image
	zipPath = dirOutput + "Measurements_ROI_" + nomImage + ".zip";
	if (File.exists(zipPath)) File.delete(zipPath);
	roiManager("Save", zipPath);
	// Rebuild the Results table: File, Roi, Length, Unit
	run("Clear Results");
	if (nResults > 0) Table.deleteRows("Results", 0, nResults - 1);
	for (i = 0; i < n; i++) {
		setResult("File", i, nomImage);
		setResult("Roi", i, "Line" + (i + 1));
		setResult("Length", i, lengths[i]);
		setResult("Unit", i, unitL);
	}
	updateResults();
	// Excel export of the image (Read and Write Excel plugin)
	xlsxPath = dirOutput + "Measurements_" + nomImage + ".xlsx";
	if (File.exists(xlsxPath)) {
		File.delete(xlsxPath);
		if (File.exists(xlsxPath))
			exit("Cannot replace: " + xlsxPath + "\nClose Excel and relaunch the macro.");
	}
	run("Read and Write Excel", "no_count_column dataset_label=[" + nomImage + "] file=[" + xlsxPath + "] sheet=[Measurements]");
	// Return ONE value (no arrays of arrays in the macro language)
	return lengths;
}

// Calibrated length of the active ROI: sum of the segments between
// consecutive points (coordinates in pixels x pixel size)
function activeRoiLengthMeas() {
	getPixelSize(unitL, pw, ph);
	Roi.getCoordinates(x, y);
	n = lengthOf(x);
	if (n < 2) return 0;
	L = 0;
	for (i = 1; i < n; i++) {
		dx = (x[i] - x[i-1]) * pw;
		dy = (y[i] - y[i-1]) * ph;
		L = L + sqrt(dx*dx + dy*dy);
	}
	return L;
}

// Channel name detection in the Bio-Formats metadata:
// CZI (Information|Image|Channel|Name #N), ND (WaveNameN),
// LIF (ChannelName/DyeName heuristic, order checked in the dialog).
// Fallback: C1..Cn.
function detectChannelNamesMeas(info, nbCanaux) {
	names = newArray(nbCanaux);
	for (i = 0; i < nbCanaux; i++) names[i] = "C" + (i + 1);
	if (info == "" || nbCanaux < 2) return names;
	lines = split(info, "\n");
	format = 0;
	if (indexOf(info, "Information|Image|Channel|Name") >= 0) format = 1;
	else if (indexOf(info, "WaveName") >= 0) format = 2;
	else if (indexOf(info, "ChannelName") >= 0 || indexOf(info, "DyeName") >= 0) format = 3;
	if (format == 1) {
		for (i = 0; i < nbCanaux; i++) {
			v = infoValueMeas(lines, "Information|Image|Channel|Name #" + (i + 1));
			if (v != "") names[i] = v;
		}
	} else if (format == 2) {
		for (i = 0; i < nbCanaux; i++) {
			v = infoValueMeas(lines, "WaveName" + i);
			if (v == "") v = infoValueMeas(lines, "WaveName" + (i + 1));
			if (v != "") names[i] = v;
		}
	} else if (format == 3) {
		idx = 0;
		for (k = 0; k < lengthOf(lines); k++) {
			line = lines[k];
			p = indexOf(line, " = ");
			if (p >= 0) {
				key = substring(line, 0, p);
				val = substring(line, p + 3);
				if (endsWith(key, "ChannelName") || endsWith(key, "DyeName")) {
					if (indexOf(val, "Leica/") == 0) val = substring(val, 7);
					val = replace(val, "/", "-");
					alreadySeen = false;
					for (j = 0; j < idx; j++)
						if (names[j] == val) alreadySeen = true;
					if (!alreadySeen && val != "" && idx < nbCanaux) {
						names[idx] = val;
						idx = idx + 1;
					}
				}
			}
		}
	}
	for (i = 0; i < nbCanaux; i++) names[i] = replace(names[i], "/", "-");
	return names;
}

// Value of a key in the metadata ("key = value" lines)
function infoValueMeas(lines, key) {
	keyPrefix = key + " = ";
	for (k = 0; k < lengthOf(lines); k++) {
		if (startsWith(lines[k], keyPrefix)) {
			val = substring(lines[k], lengthOf(keyPrefix));
			if (lengthOf(val) >= 2 && startsWith(val, "\"") && endsWith(val, "\""))
				val = substring(val, 1, lengthOf(val) - 1);
			return val;
		}
	}
	return "";
}

// Excel export of the batch recap file
function exportRecapMes() {
	run("Clear Results");
	if (nResults > 0) Table.deleteRows("Results", 0, nResults - 1);
	for (i = 0; i < measNbMeasures; i++) {
		setResult("File", i, measRecapFile[i]);
		setResult("Roi", i, mesRecapRoi[i]);
		setResult("Length", i, measRecapLength[i]);
		setResult("Unit", i, measRecapUnit[i]);
	}
	updateResults();
	recapPath = dirOutput + "Measurements_Recap.xlsx";
	if (File.exists(recapPath)) {
		File.delete(recapPath);
		if (File.exists(recapPath))
			exit("Cannot replace: " + recapPath + "\nClose Excel and relaunch the macro.");
	}
	run("Read and Write Excel", "no_count_column dataset_label=[Batch recap] file=[" + recapPath + "] sheet=[Measurements]");
	print("[Measurement] Batch recap exported: " + recapPath);
}

// ============================================================
// WORKFLOW SETTINGS (upstream dialog)
// To add a future method: extend the corresponding array + add its block
// below (pre-processing or quantification).
// ============================================================
setBatchMode(false); // images are shown during processing

// Timer
startTime = getTime();

// ============================================================
// SAVED SETTINGS: the choices of a previous session can be loaded
// (and the current ones saved at the end of the run). File:
//   <user home>/ScopeQuant_settings.txt
// The interactive steps that depend on the images (Manual ROI drawing
// channel dialog, ROI tracing, manual threshold) are NEVER restored: they
// always ask the user. No purge prompt anymore: the previous outputs are
// archived automatically.
// ============================================================
// ============ SETTINGS FILE LOCATION ============
// Priority: (1) the constant below (power users, forces the location),
// (2) the POINTER file "ScopeQuant_settings_location.txt" in the
// user home folder (1 line = full path of the settings file; it is
// updated automatically when the user changes the "Settings file"
// field of the "Save settings" dialog - NO code editing, NO extra
// dialog window), (3) default: user home folder.
settingsLocation = "";   // "" = normal operation (pointer + dialog field)

// True if the path is usable as a settings FILE: not empty, no trailing
// separator, and NOT an existing folder (File.isDirectory; a folder path
// here crashes File.openAsString with "Access denied", bug report from internal testing).
// A not-yet-existing path is accepted (new file created at the next save).
function isSettingsFileUsable(path) {
	if (path == "") return false;
	if (endsWith(path, "/") || endsWith(path, "\\")) return false;
	if (!File.exists(path)) return true;
	if (File.isDirectory(path)) return false;
	return true;
}

settingsHomeDir = getDirectory("home");
pointerFile = settingsHomeDir + "ScopeQuant_settings_location.txt";
settingsFile = settingsHomeDir + "ScopeQuant_settings.txt";
if (settingsLocation != "") {
	if (endsWith(settingsLocation, "/") || endsWith(settingsLocation, "\\")) {
		settingsFile = settingsLocation + "ScopeQuant_settings.txt";
	} else {
		settingsFile = settingsLocation;
	}
	if (isSettingsFileUsable(settingsFile)) {
		print("Settings file (forced by the macro code): " + settingsFile);
	} else {
		print("WARNING: the location forced by the macro code is a FOLDER, not a settings file: " + settingsLocation + " - using the default instead: " + settingsHomeDir + "ScopeQuant_settings.txt");
		settingsFile = settingsHomeDir + "ScopeQuant_settings.txt";
	}
} else if (File.exists(pointerFile)) {
	pointerPath = trim(File.openAsString(pointerFile));
	if (pointerPath != "") {
		if (!File.exists(pointerPath) || isSettingsFileUsable(pointerPath)) {
			settingsFile = pointerPath;
			print("Settings file (pointer file): " + settingsFile);
		} else {
			print("WARNING: the pointer file points to a FOLDER, not a settings file: " + pointerPath);
			print("WARNING: the pointer is ignored and deleted (self-healing) - using: " + settingsFile);
			File.delete(pointerFile);
		}
	}
} else {
	print("Settings file (default): " + settingsFile);
}
settingsLoaded = 0;



// Reads one "key=value" line of the settings file ("" if not found)
function readSetting(key) {
	if (!File.exists(settingsFile)) return "";
	contents = File.openAsString(settingsFile);
	lines = split(contents, "\n");
	for (l = 0; l < lengthOf(lines); l++) {
		pos = indexOf(lines[l], "=");
		if (pos > 0) {
			if (trim(substring(lines[l], 0, pos)) == key) {
				return trim(substring(lines[l], pos + 1, lengthOf(lines[l])));
			}
		}
	}
	return "";
}

// True if "valeur" is one of the elements of "liste"
function valueInList(valeur, liste) {
	for (v = 0; v < lengthOf(liste); v++) {
		if (liste[v] == valeur) return true;
	}
	return false;
}

// Settings file found -> propose to load it, WITH the detail of the
// saved choices in the same dialog (so the user can check BEFORE
// loading that they are the right ones)
if (File.exists(settingsFile) && !File.isDirectory(settingsFile)) {
	// Read every value into a variable FIRST: comparing a function
	// call directly to a string in a condition is not reliable in
	// the ImageJ macro language ("Numeric return value expected")
	rPre = readSetting("preprocessing");
	rQuant = readSetting("quantification");
	rInput = readSetting("input_folder");
	rWork = readSetting("working_folder");
	rPair = readSetting("weka_pair");
	rWekaF = readSetting("weka_folder");
	rThrType = readSetting("threshold_type");
	rThrMeth = readSetting("threshold_method");
	rPart = readSetting("particles_choice");
	rMinS = readSetting("min_size");
	rMaxS = readSetting("max_size");
	rMinC = readSetting("min_circ");
	rMaxC = readSetting("max_circ");
	rShow = readSetting("show");
	rExcl = readSetting("exclude_edges_3d");
	rMeth = readSetting("measure_method");
	rProbSlice = readSetting("weka_slice");
	if (rProbSlice == "") rProbSlice = "1";
	settingsDetail = "Pre-processing: " + rPre;
	settingsDetail = settingsDetail + "\nQuantification: " + rQuant;
	if (rInput != "") {
		settingsDetail = settingsDetail + "\nInput folder: " + rInput;
	}
	if (rWork != "") {
		settingsDetail = settingsDetail + "\nWorking/Output folder: " + rWork;
	}
	if (rQuant == "Weka segmentation" || rQuant == "Weka 3D_alpha") {
		settingsDetail = settingsDetail + "\nWeka pair: " + rPair + " (in " + rWekaF + ")";
		settingsDetail = settingsDetail + "\nThreshold: " + rThrType + " - " + rThrMeth;
		settingsDetail = settingsDetail + "\nAnalyze Particles: " + rPart;
		if (rPart == "Yes") {
			settingsDetail = settingsDetail + "\n  size " + rMinS + "-" + rMaxS + ", circularity " + rMinC + "-" + rMaxC + ", show " + rShow;
		}
		if (rQuant == "Weka segmentation") {
			settingsDetail = settingsDetail + "\nProbability map slice: " + rProbSlice;
		}
	}
	if (rQuant == "Weka 3D_alpha") {
		settingsDetail = settingsDetail + "\n3D edge exclusion: " + rExcl;
	}
	if (rQuant == "Size measurement (manual)") {
		settingsDetail = settingsDetail + "\nMeasurement method: " + rMeth;
	}
	// Loop: "Choose another settings file..." re-reads the chosen file and
	// asks again, so the displayed detail always matches the loaded file
	askAgainSettings = true;
	while (askAgainSettings) {
		Dialog.create("Saved settings");
		Dialog.addMessage("A settings file from a previous session was found:\n" + settingsFile + "\n\n" + settingsDetail + "\n\nUse the saved settings?");
		Dialog.addRadioButtonGroup("Use the saved settings?", newArray("Yes", "No", "Choose another settings file..."), 1, 3, "Yes");
		Dialog.show();
		settingsAnswer = Dialog.getRadioButton();
		if (settingsAnswer == "Yes") {
			settingsLoaded = 1;
			askAgainSettings = false;
		} else if (settingsAnswer == "No") {
			askAgainSettings = false;
		} else {
			// "Choose another settings file...": choose the FOLDER containing
			// the settings files, then pick the file in a dropdown.
			// Uses getDirectory + getFileList + Dialog only: the
			// File.openDialog and isFunctionAvailable functions do NOT exist
			// in this Fiji (bug seen in internal testing: "Undefined identifier")
			otherSettingsFile = "";
			settingsFolderChoice = getDirectory("Choose the folder containing the settings files");
			if (settingsFolderChoice != "") {
				settingsFolderList = getFileList(settingsFolderChoice);
				settingsTxtCount = 0;
				for (sf = 0; sf < lengthOf(settingsFolderList); sf++) {
					if (endsWith(toLowerCase(settingsFolderList[sf]), ".txt")) {
						settingsTxtCount = settingsTxtCount + 1;
					}
				}
				if (settingsTxtCount == 0) {
					print("WARNING: no .txt settings file found in: " + settingsFolderChoice);
				} else {
					settingsTxtNames = newArray(settingsTxtCount);
					sfw = 0;
					for (sf = 0; sf < lengthOf(settingsFolderList); sf++) {
						if (endsWith(toLowerCase(settingsFolderList[sf]), ".txt")) {
							settingsTxtNames[sfw] = settingsFolderList[sf];
							sfw = sfw + 1;
						}
					}
					Dialog.create("Settings file");
					Dialog.addMessage("Folder: " + settingsFolderChoice);
					Dialog.addChoice("Settings file: ", settingsTxtNames, settingsTxtNames[0]);
					Dialog.show();
					settingsChosenName = Dialog.getChoice();
					otherSettingsFile = settingsFolderChoice + settingsChosenName;
				}
			}
			if (otherSettingsFile == "") {
				print("Settings file choice cancelled - keeping: " + settingsFile);
			} else {
				settingsFile = otherSettingsFile;
				// Remember the choice in the pointer file (same behaviour as the
				// "Save settings" dialog), unless the location is forced by the
				// macro code
				if (settingsLocation == "") {
					File.delete(pointerFile);
					if (settingsFile != settingsHomeDir + "ScopeQuant_settings.txt") {
						File.append(settingsFile + "\n", pointerFile);
						print("Settings file chosen by the user - pointer updated: " + settingsFile);
					} else {
						print("Back to the default settings location (pointer removed).");
					}
				} else {
					print("Settings file chosen by the user (location forced by the macro code - pointer not updated): " + settingsFile);
				}
				// Re-read every value from the chosen file (block duplicated on
				// purpose: global writes from inside a function are not reliable)
				rPre = readSetting("preprocessing");
				rQuant = readSetting("quantification");
				rInput = readSetting("input_folder");
				rWork = readSetting("working_folder");
				rPair = readSetting("weka_pair");
				rWekaF = readSetting("weka_folder");
				rThrType = readSetting("threshold_type");
				rThrMeth = readSetting("threshold_method");
				rPart = readSetting("particles_choice");
				rMinS = readSetting("min_size");
				rMaxS = readSetting("max_size");
				rMinC = readSetting("min_circ");
				rMaxC = readSetting("max_circ");
				rShow = readSetting("show");
				rExcl = readSetting("exclude_edges_3d");
				rMeth = readSetting("measure_method");
				rProbSlice = readSetting("weka_slice");
				if (rProbSlice == "") rProbSlice = "1";
				settingsDetail = "Pre-processing: " + rPre;
				settingsDetail = settingsDetail + "\nQuantification: " + rQuant;
				if (rInput != "") {
					settingsDetail = settingsDetail + "\nInput folder: " + rInput;
				}
				if (rWork != "") {
					settingsDetail = settingsDetail + "\nWorking/Output folder: " + rWork;
				}
				if (rQuant == "Weka segmentation" || rQuant == "Weka 3D_alpha") {
					settingsDetail = settingsDetail + "\nWeka pair: " + rPair + " (in " + rWekaF + ")";
					settingsDetail = settingsDetail + "\nThreshold: " + rThrType + " - " + rThrMeth;
					settingsDetail = settingsDetail + "\nAnalyze Particles: " + rPart;
					if (rPart == "Yes") {
						settingsDetail = settingsDetail + "\n  size " + rMinS + "-" + rMaxS + ", circularity " + rMinC + "-" + rMaxC + ", show " + rShow;
					}
					if (rQuant == "Weka segmentation") {
						settingsDetail = settingsDetail + "\nProbability map slice: " + rProbSlice;
					}
				}
				if (rQuant == "Weka 3D_alpha") {
					settingsDetail = settingsDetail + "\n3D edge exclusion: " + rExcl;
				}
				if (rQuant == "Size measurement (manual)") {
					settingsDetail = settingsDetail + "\nMeasurement method: " + rMeth;
				}
			}
		}
	}
}

// Load + validate the saved workflow choices and folders.
// Any invalid/missing value falls back to the normal interactive flow.
if (settingsLoaded == 1) {
	preProcessing = readSetting("preprocessing");
	quantification = readSetting("quantification");
	if ((preProcessing != "Manual ROI Drawing" && preProcessing != "Weka training" && preProcessing != "Image review" && preProcessing != "None") ||
		(quantification != "Weka segmentation" && quantification != "Weka 3D_alpha" && quantification != "Size measurement (manual)" && quantification != "None")) {
		print("WARNING: saved workflow choices invalid - asking again.");
		settingsLoaded = 0;
	}
}
if (settingsLoaded == 1) {
	dirOutput = readSetting("working_folder");
	if (dirOutput == "" || !File.exists(dirOutput)) {
		print("WARNING: saved working/output folder not found: " + dirOutput);
		settingsLoaded = 0;
	}
}
if (settingsLoaded == 1) {
	dirInput = "";
	if (preProcessing == "Manual ROI Drawing" || preProcessing == "Weka training" || preProcessing == "Image review") {
		dirInput = readSetting("input_folder");
		if (dirInput == "" || !File.exists(dirInput)) {
			print("WARNING: saved input folder not found: " + dirInput);
			settingsLoaded = 0;
		}
	}
}
if (settingsLoaded == 1) {
	if (dirInput != "") print("INPUT folder: " + dirInput);
	print("OUTPUT folder: " + dirOutput);
	print("Loaded from settings: " + settingsFile);
}

if (settingsLoaded == 0) {

Dialog.create("Workflow settings");
Dialog.addChoice("Pre-processing:", newArray("Manual ROI Drawing", "Weka training", "Image review", "None"), "Manual ROI Drawing");
Dialog.addChoice("Quantification:", newArray("Weka segmentation", "Weka 3D_alpha", "Size measurement (manual)", "None"), "Weka segmentation");
Dialog.show();
preProcessing = Dialog.getChoice();
quantification = Dialog.getChoice();
print("WORKFLOW - Pre-processing: " + preProcessing + " | Quantification: " + quantification);

// ------------------------------------------------------------
// FOLDERS (chosen by the user)
//   - Manual ROI Drawing mode: INPUT first (raw images), then OUTPUT
//     (working + results, also receives the ManualROIDrawing_<Channel>
//     subfolders; previous outputs archived at startup)
//   - None mode: ONE single WORKING folder, chosen in place of
//     the input/output pair (nothing is transferred): it already
//     contains the images to quantify AND receives the results
// ------------------------------------------------------------
dirInput = "";
dirOutput = "";
if (preProcessing == "Manual ROI Drawing" || preProcessing == "Weka training" || preProcessing == "Image review") {
    dirInput = getDirectory("Choose the INPUT folder (images to process)");
    if (dirInput == "") {
        exit("No input folder selected: macro stopped.");
    }
    dirOutput = getDirectory("Choose the OUTPUT folder (working + results)");
    if (dirOutput == "") {
        exit("No output folder selected: macro stopped.");
    }
    if (dirInput == dirOutput) {
        exit("The INPUT and OUTPUT folders must be DIFFERENT: macro stopped.");
    }
    print("INPUT folder: " + dirInput);
    print("OUTPUT folder: " + dirOutput);
} else {
    dirOutput = getDirectory("Choose the WORKING folder (already contains the images to quantify, receives the results)");
    if (dirOutput == "") {
        exit("No working folder selected: macro stopped.");
    }
    print("WORKING folder (input = output): " + dirOutput);
}

} // end of "settings NOT loaded" (normal interactive flow)

// ============================================================
// COMMON INIT
// ============================================================

// ============================================================
// AUTOMATIC ARCHIVAL of the outputs of the previous runs:
// the detected workflow outputs are MOVED (never deleted) into a
// timestamped subfolder of the dedicated SIBLING folder
//   <parent of the output folder>/Previous_runs/Run_<timestamp>/
// The raw images to quantify are NEVER touched (isWorkflowOutput
// matches only the workflow outputs, including the ManualROIDrawing_
// subfolders and the Measurements_*/Mesures_* files). Files locked
// in Excel are left in place with a warning. No dialog: every run
// starts on a clean output folder, nothing can be lost by mistake.
// ============================================================
// SKIPPED when pre-processing is None: the working folder is then
// managed by the user (pre-processing outputs must stay in place
// for the quantification and the Excel summary).
if (preProcessing != "None") {
fileList = getFileList(dirOutput);
// v1.0.3 (option B): channel images transferred to the root by a previous run
// ("<X>_<Channel>.tif") are archived too when their ROI zip
// "<X>_ManualROIDrawing.zip" is present in the same folder: they are
// recognizable previous-transfer copies, user-placed images stay untouched.
transferCopy = newArray(lengthOf(fileList));
for (i = 0; i < lengthOf(fileList); i++) {
    transferCopy[i] = false;
    if (endsWith(toLowerCase(fileList[i]), ".tif")) {
        for (j = 0; j < lengthOf(fileList); j++) {
            if (endsWith(toLowerCase(fileList[j]), "_manualroidrawing.zip")) {
                archZipBase = substring(fileList[j], 0, lengthOf(fileList[j]) - lengthOf("_ManualROIDrawing.zip"));
                if (startsWith(fileList[i], archZipBase + "_")) {
                    transferCopy[i] = true;
                }
            }
        }
    }
}
nbToArchive = 0;
for (i = 0; i < lengthOf(fileList); i++) {
    if (isWorkflowOutput(fileList[i]) || transferCopy[i]) nbToArchive = nbToArchive + 1;
}
if (nbToArchive == 0) {
    print("Output folder clean: nothing to archive.");
} else {
    // dedicated sibling folder of the output folder
    parentDirOut = dirOutput;
    if (endsWith(parentDirOut, "/") || endsWith(parentDirOut, "\\")) {
        parentDirOut = substring(parentDirOut, 0, lengthOf(parentDirOut) - 1);
    }
    sepP = lastIndexOf(parentDirOut, "/");
    sepB = lastIndexOf(parentDirOut, "\\");
    if (sepB > sepP) sepP = sepB;
    if (sepP < 0) {
        // drive root (ex. "C:"): dedicated folder INSIDE the output folder
        archiveRoot = dirOutput + "Previous_runs/";
    } else {
        archiveRoot = substring(parentDirOut, 0, sepP + 1) + "Previous_runs/";
    }
    if (!File.exists(archiveRoot)) {
        File.makeDirectory(archiveRoot);
        if (!File.exists(archiveRoot)) {
            print("WARNING: could not create the archive folder: " + archiveRoot);
        }
    }
    // timestamped subfolder (month is 0-based in getDateAndTime) + counter
    // against same-second collisions
    getDateAndTime(archYear, archMonth, archDow, archDay, archHour, archMin, archSec, archMsec);
    archMonth = archMonth + 1;
    archiveRun = archiveRoot + "Run_" + archYear + "-" + twoDigits(archMonth) + "-" + twoDigits(archDay) + "_" + twoDigits(archHour) + "h" + twoDigits(archMin) + "m" + twoDigits(archSec) + "/";
    archIdx = 0;
    while (File.exists(archiveRun)) {
        archIdx = archIdx + 1;
        archiveRun = archiveRoot + "Run_" + archYear + "-" + twoDigits(archMonth) + "-" + twoDigits(archDay) + "_" + twoDigits(archHour) + "h" + twoDigits(archMin) + "m" + twoDigits(archSec) + "_" + archIdx + "/";
    }
    File.makeDirectory(archiveRun);
    nbArchived = 0;
    nbFailed = 0;
    for (i = 0; i < lengthOf(fileList); i++) {
        if (isWorkflowOutput(fileList[i]) || transferCopy[i]) {
            archSrcName = fileList[i];
            archDstName = archSrcName;
            if (endsWith(archDstName, "/")) archDstName = substring(archDstName, 0, lengthOf(archDstName) - 1);
            File.rename(dirOutput + archSrcName, archiveRun + archDstName);
            if (File.exists(dirOutput + archSrcName)) {
                nbFailed = nbFailed + 1;
                print("WARNING: could not archive (open in Excel?): " + dirOutput + archSrcName);
            } else {
                nbArchived = nbArchived + 1;
                if (transferCopy[i]) {
                    print("Archived (previous transfer copy): " + archSrcName);
                } else {
                    print("Archived: " + archSrcName);
                }
            }
        }
    }
    print("Automatic archival: " + nbArchived + " previous output(s) moved to " + archiveRun);
    if (nbFailed > 0) {
        print("WARNING: " + nbFailed + " file(s) could NOT be archived (locked?) and stay in the output folder: duplicates possible in this run - see the WARNING lines above.");
    }
}
} else {
    print("Pre-processing None: the working folder is used as-is; its previous outputs are NOT archived.");
}
fileList = "";

// Close open windows
if (isOpen("Results")) {
    close("Results");
}
if (isOpen("Log")) {
    close("Log");
}
if (isOpen("Exception")) {
    close("Exception");
}
// ROI Manager: closing the window does NOT clear its list -> explicit reset
run("ROI Manager...");
if (roiManager("count") > 0) {
    roiManager("Reset");
    print("ROI Manager reset (previous list cleared).");
}
close("ROI Manager");

run("Set Measurements...", "area mean min display add redirect=None decimal=5"); // locks the output columns

// ============================================================
// PRE-PROCESSING BLOCK
// ============================================================
if (preProcessing == "Manual ROI Drawing") {

// Files from the image input folder
dirW = dirInput;
dirSave = dirOutput;

filelist = getFileList(dirW);
numFile = lengthOf(filelist);
setTool("polygon"); // switch the tool to polygon
num = 0;
namesDefined = 0;   // set to 1 after the channel dialog (first opened image)
nbMeas = 0;         // number of measurements stored for the recap table
run("Bio-Formats Macro Extensions");

// Global channel variables (filled from the first opened image)
channelNames = newArray(5);
saveChannels = newArray(5);
nameChoices = newArray(1);
nbChannelsRef = 1;
channelOfInterest = 1;
namesDetected = 0;
imageLabel = "";

// Measurement storage arrays (max 1000)
mFile = newArray(1000);
mChannel = newArray(1000);
mRoi = newArray(1000);
mSlice = newArray(1000);
mArea = newArray(1000);
mMean = newArray(1000);
mMin = newArray(1000);
mMax = newArray(1000);

// ============================================================
// MAIN LOOP (Manual ROI drawing)
// ============================================================
for (i = 0; i < lengthOf(filelist); i++) {
    file = filelist[i];
    skip = isNonImage(file);
    if (skip) {
        print("File ignored: " + file);   // trace of exclusions in the Log
    }

    if (!skip) {
        path = dirW + file;
        Ext.setId(path); // bioformat file
        Ext.getSeriesCount(seriesCount);
        print(file + " : " + seriesCount + " series");
        print(dirW + File.separator + filelist[i]);

        for (s = 1; s <= seriesCount; s++) {
            num = num + 1;
            run("Bio-Formats Importer", "open=[" + path + "] color_mode=Grayscale rois_import=[ROI manager] view=Hyperstack stack_order=XYCZT series_" + s);
            getDimensions(w, h, nChannels, nbSlices, nFrames); // Image Information
            print(getTitle() + " : " + nChannels + " channels, " + nbSlices + " Z, " + nFrames + " T"); // Verify Image Information
            if (nChannels > 5) {
                print("WARNING: " + nChannels + " channels, only the first 5 are handled by the macro.");
            }
            numSlices = nbSlices;

            // --------------------------------------------------------
            // CHANNEL NAME DETECTION + DIALOG (first opened image only)
            // --------------------------------------------------------
            if (namesDefined == 0) {
                metaInfo = getMetadata("Info");

                nbChannelsRef = nChannels;
                if (nbChannelsRef > 5) {
                    nbChannelsRef = 5; // the macro handles up to 5 channels
                }
                if (nbChannelsRef < 1) {
                    nbChannelsRef = 1;
                }

                for (k = 0; k < 5; k++) {
                    channelNames[k] = "";
                }
                namesDetected = 0;

                if (indexOf(metaInfo, "<Channel") >= 0) {
                    // ---- OME-XML format: <Channel ... Name="xxx" ...> ----
                    counter = 0;
                    pos = 0;
                    done = false;
                    while (counter < nChannels && !done) {
                        p = indexOf(metaInfo, "<Channel", pos);
                        if (p == -1) {
                            done = true;
                        } else {
                            end = indexOf(metaInfo, ">", p);
                            if (end == -1) {
                                done = true;
                            } else {
                                block = substring(metaInfo, p, end);
                                name = "";
                                namePos = indexOf(block, "Name=\"");
                                if (namePos >= 0) {
                                    start = namePos + 6;
                                    quotePos = indexOf(block, "\"", start);
                                    if (quotePos > start) {
                                        name = substring(block, start, quotePos);
                                    }
                                }
                                if (name == "") {
                                    namePos = indexOf(block, "Fluor=\"");
                                    if (namePos >= 0) {
                                        start = namePos + 7;
                                        quotePos = indexOf(block, "\"", start);
                                        if (quotePos > start) {
                                            name = substring(block, start, quotePos);
                                        }
                                    }
                                }
                                if (counter < 5) {
                                    channelNames[counter] = name;
                                }
                                if (name == "") {
                                    namesDetected = 0;
                                } else {
                                    namesDetected = 1;
                                }
                                pos = end;
                                counter = counter + 1;
                            }
                        }
                    }
                } else {
                    // ---- "key = value" format (Bio-Formats original metadata, e.g. .czi) ----
                    // WARNING: split() treats its delimiter as a regular expression:
                    // " | " means "space OR space" and cuts the string anywhere (the keys
                    // were destroyed in earlier versions). The real separator is the
                    // newline character.
                    segments = split(metaInfo, "\n");
                    if (lengthOf(segments) <= 1) {
                        segments = split(metaInfo, " \\| ");
                    }
                    nbFound = 0;
                    nbDebug = 0;
                    for (j = 0; j < lengthOf(segments); j++) {
                        seg = segments[j];
                        eqPos = indexOf(seg, " = ");
                        if (eqPos > 0) {
                            key = trim(substring(seg, 0, eqPos));
                            val = trim(substring(seg, eqPos + 3, lengthOf(seg)));
                            lkey = toLowerCase(key);
                            if (indexOf(lkey, "channel") >= 0) {
                                // limited debug: keys containing "Channel" (max 50 lines)
                                if (nbDebug < 50) {
                                    print("DEBUG channel meta: [" + key + "] = [" + val + "]");
                                    nbDebug = nbDebug + 1;
                                }
                                // numbered keys "...Channel|Name #N" (ZEN/CZI format:
                                // "Information|Image|Channel|Name #1 = EGFP")
                                if (matches(key, ".*[Nn]ame( #[0-9]+)$") ||
                                    matches(key, ".*[Ff]luor( #[0-9]+)$") ||
                                    matches(key, ".*[Dd]ye( #[0-9]+)$")) {
                                    hashPos = lastIndexOf(key, "#");
                                    if (hashPos >= 0) {
                                        chanIndex = parseInt(substring(key, hashPos + 1, lengthOf(key)));
                                        if (chanIndex >= 1 && chanIndex <= 5) {
                                            if (lengthOf(channelNames[chanIndex - 1]) == 0) {
                                                channelNames[chanIndex - 1] = val;
                                                nbFound = nbFound + 1;
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }

                    // MetaMorph/Nikon ND format: "WaveName<N> = \"...\"" (one key per channel)
                    if (nbFound == 0) {
                        for (k = 1; k <= nChannels && k <= 5; k++) {
                            key = "WaveName" + k + " = ";
                            p = indexOf(metaInfo, key);
                            if (p >= 0) {
                                start = p + lengthOf(key);
                                end = indexOf(metaInfo, "\n", start);
                                if (end == -1) {
                                    end = lengthOf(metaInfo);
                                }
                                name = trim(substring(metaInfo, start, end));
                                name = replace(name, "\"", "");
                                if (lengthOf(name) > 0) {
                                    channelNames[k - 1] = name;
                                    nbFound = nbFound + 1;
                                }
                            }
                        }
                    }

                    // If no numbered name: unnumbered "...Channel|Name" keys
                    // taken in order of appearance (other formats)
                    if (nbFound == 0) {
                        seq = 0;
                        for (j = 0; j < lengthOf(segments); j++) {
                            seg = segments[j];
                            eqPos = indexOf(seg, " = ");
                            if (eqPos > 0) {
                                key = trim(substring(seg, 0, eqPos));
                                val = trim(substring(seg, eqPos + 3, lengthOf(seg)));
                                lkey = toLowerCase(key);
                                if (indexOf(lkey, "channel") >= 0 && indexOf(key, "#") < 0 &&
                                    (endsWith(lkey, "name") || endsWith(lkey, "fluor") || endsWith(lkey, "dye"))) {
                                    if (seq < nChannels && seq < 5) {
                                        channelNames[seq] = val;
                                        seq = seq + 1;
                                    }
                                }
                            }
                        }
                        nbFound = seq;
                    }

                    // Leica LIF format: heuristic proposal from "...ChannelName"
                    // and "...DyeName" keys (names not indexed by channel)
                    if (nbFound == 0) {
                        seq = 0;
                        for (j = 0; j < lengthOf(segments) && seq < nChannels && seq < 5; j++) {
                            seg = segments[j];
                            eqPos = indexOf(seg, " = ");
                            if (eqPos > 0) {
                                key = trim(substring(seg, 0, eqPos));
                                lkey = toLowerCase(key);
                                if (endsWith(lkey, "channelname") || endsWith(lkey, "dyename")) {
                                    val = trim(substring(seg, eqPos + 3, lengthOf(seg)));
                                    if (startsWith(val, "Leica/")) {
                                        val = substring(val, 7, lengthOf(val));
                                    }
                                    val = replace(val, "/", "-");
                                    if (lengthOf(val) > 0 && !matches(val, ".*[Cc]hannel ?[0-9]+.*")) {
                                        alreadySeen = false;
                                        for (k = 0; k < seq; k++) {
                                            if (channelNames[k] == val) {
                                                alreadySeen = true;
                                            }
                                        }
                                        if (!alreadySeen) {
                                            channelNames[seq] = val;
                                            seq = seq + 1;
                                        }
                                    }
                                }
                            }
                        }
                        if (seq >= nChannels) {
                            print("PROPOSED Leica names (order to be checked in the dialog).");
                            nbFound = seq;
                        }
                    }

                    if (nbFound >= nChannels) {
                        namesDetected = 1;
                    } else if (nbFound > 0) {
                        print("DEBUG: " + nbFound + " channel name(s) found for " + nChannels + " channel(s): fill in the missing ones.");
                    }
                }

                // Cleanup: the "/" character is forbidden in a folder name
                for (k = 0; k < nbChannelsRef; k++) {
                    channelNames[k] = replace(channelNames[k], "/", "-");
                }

                // A generic name ("Channel 1", "C1"...) is considered as not detected
                for (k = 0; k < nbChannelsRef; k++) {
                    if (lengthOf(channelNames[k]) == 0 || matches(channelNames[k], ".*[Cc]hannel.*[0-9].*")) {
                        namesDetected = 0;
                    }
                }

                // Default values C1, C2, C3... for channels without a name
                for (k = 0; k < 5; k++) {
                    if (lengthOf(channelNames[k]) == 0) {
                        channelNames[k] = "C" + (k + 1);
                    }
                }

                if (namesDetected) {
                    print("Channel names DETECTED in the metadata.");
                } else {
                    print("Channel names NOT detected: manual entry requested (default C1, C2, C3...).");
                }
                for (k = 0; k < nbChannelsRef; k++) {
                    print("Channel " + (k + 1) + " : " + channelNames[k]);
                }

                // Upstream dialog: names, channel of interest, channels to save
                nameChoices = newArray(nbChannelsRef);
                for (k = 0; k < nbChannelsRef; k++) {
                    nameChoices[k] = channelNames[k];
                }
                for (k = 0; k < 5; k++) {
                    saveChannels[k] = false;
                }

                Dialog.create("Channels and channel of interest");
                if (namesDetected) {
                    Dialog.addMessage("Channel names detected in the metadata.\nCorrect them if needed, then choose the channel of interest.");
                } else {
                    Dialog.addMessage("Channel names NOT detected.\nEnter each channel name: applied to all images of the batch.");
                }
                for (k = 0; k < nbChannelsRef; k++) {
                    Dialog.addString("Name of channel " + (k + 1), channelNames[k], 20);
                    Dialog.addCheckbox("Save channel " + (k + 1), true);
                }
                Dialog.addChoice("Channel of interest (displayed during processing)", nameChoices, nameChoices[0]);
                Dialog.show();

                for (k = 0; k < nbChannelsRef; k++) {
                    channelNames[k] = Dialog.getString();
                    channelNames[k] = replace(channelNames[k], "/", "-"); // forbidden in a folder name
                    saveChannels[k] = Dialog.getCheckbox();
                }
                channelOfInterestName = Dialog.getChoice();

                // index (1 to 5) of the channel of interest
                channelOfInterest = 1;
                for (k = 0; k < nbChannelsRef; k++) {
                    if (nameChoices[k] == channelOfInterestName) {
                        channelOfInterest = k + 1;
                    }
                }
                print("Channel of interest : " + channelNames[channelOfInterest - 1]);
                namesDefined = 1;
            }

            // Image label for the "File" column of the recap table
            imageLabel = file;
            if (seriesCount > 1) {
                imageLabel = file + " series " + s;
            }

            // Show the channel of interest during the segmentation
            // IMPORTANT: set the Z slice FIRST, then the channel,
            // because setSlice/Stack.setSlice also resets the displayed channel
            if (numSlices > 1) {
                Stack.setSlice(numSlices); // last Z slice
            }
            if (nChannels >= channelOfInterest) {
                Stack.setChannel(channelOfInterest);
            }
            Stack.getPosition(cCurrent, zCurrent, tCurrent);
            print("Display before segmentation: channel " + cCurrent + "/" + nChannels + " (" + channelNames[channelOfInterest - 1] + "), slice " + zCurrent);

            id = getImageID();

            // --------------------------------------------------------
            // SEGMENTATION SESSIONS: one Z TARGET per session
            // (one slice, a range of slices, or the whole stack;
            //  several targets possible per image)
            // --------------------------------------------------------
            run("ROI Manager...");
            if (roiManager("count") > 0) {
                roiManager("Reset");
            }

            zRoiStart = newArray(100);   // Z target of each ROI (manager index)
            zRoiEnd = newArray(100);

            anotherTarget = true;
            while (anotherTarget) {
                // ---- Z TARGET (modal dialog: no image interaction required) ----
                if (numSlices > 1) {
                    Stack.getPosition(cPos, zPos, tPos);
                    Dialog.create("Z target - image " + num + "   (" + numSlices + " slices)");
                    Dialog.addMessage("Define the target of the next ROIs:");
                    Dialog.addChoice("Mode :", newArray("One slice", "Range of slices", "Whole stack"), "One slice");
                    Dialog.addNumber("Slice (One slice mode)", zPos);
                    Dialog.addNumber("From (Range mode)", 1);
                    Dialog.addNumber("To (Range mode)", numSlices);
                    Dialog.show();
                    targetMode = Dialog.getChoice();
                    targetSlice = Dialog.getNumber();
                    rangeFrom = Dialog.getNumber();
                    rangeTo = Dialog.getNumber();

                    zTargetStart = targetSlice;
                    zTargetEnd = targetSlice;
                    if (targetMode == "Range of slices") {
                        zTargetStart = rangeFrom;
                        zTargetEnd = rangeTo;
                    } else if (targetMode == "Whole stack") {
                        zTargetStart = 1;
                        zTargetEnd = numSlices;
                    }
                    // bounds safety checks
                    if (zTargetStart < 1) {
                        zTargetStart = 1;
                    }
                    if (zTargetEnd > numSlices) {
                        zTargetEnd = numSlices;
                    }
                    if (zTargetEnd < zTargetStart) {
                        tempZ = zTargetStart;
                        zTargetStart = zTargetEnd;
                        zTargetEnd = tempZ;
                    }
                } else {
                    // 2D image: no dialog, target = slice 1
                    zTargetStart = 1;
                    zTargetEnd = 1;
                }

                targetLabel = "slice " + zTargetStart;
                if (zTargetEnd > zTargetStart) {
                    targetLabel = "slices " + zTargetStart + " to " + zTargetEnd;
                }
                print("Image " + num + " : Z target = " + targetLabel);

                // display: first slice of the target + channel of interest
                Stack.setSlice(zTargetStart);
                if (nChannels >= channelOfInterest) {
                    Stack.setChannel(channelOfInterest);
                }

                // ---- segmentation session on this target ----
                tracingDone = false;
                while (!tracingDone) {
                    // tracing (waitForUser lets you draw on the image)
                    waitForUser("SEGMENTATION - image " + num + "   (displayed channel: " + channelNames[channelOfInterest - 1] + ")\n\nZ target: " + targetLabel + "\n\nTrace ONE ROI on the image, then click OK.\nROI(s) already added: " + roiManager("count"));
                    selectImage(id);
                    beforeCount = roiManager("count");
                    roiManager("Add");
                    if (roiManager("count") > beforeCount) {
                        idxR = roiManager("count") - 1;
                        if (idxR < 100) {
                            zRoiStart[idxR] = zTargetStart;
                            zRoiEnd[idxR] = zTargetEnd;
                        }
                        print("Image " + num + " : ROI added (target " + targetLabel + ") -> " + roiManager("count") + " ROI(s)");
                    } else {
                        waitForUser("No ROI traced: draw a selection on the image, then click OK.");
                    }

                    // ADD/DELETE/NEXT menu (modal, no image interaction required)
                    if (roiManager("count") > 0) {
                        menuAgain = true;
                        while (menuAgain) {
                            Dialog.create("Segmentation - image " + num + "   (" + roiManager("count") + " ROI)");
                            Dialog.addRadioButtonGroup("Next :", newArray("ADD : trace another ROI", "DELETE : delete the last ROI", "NEXT : go on to the next step"), 1, 3, "ADD : trace another ROI");
                            Dialog.show();
                            action = Dialog.getRadioButton();
                            if (startsWith(action, "ADD")) {
                                menuAgain = false;      // back to tracing
                            } else if (startsWith(action, "DELETE")) {
                                if (roiManager("count") > 0) {
                                    roiManager("Select", roiManager("count") - 1);
                                    roiManager("Delete");
                                    print("Image " + num + " : ROI deleted -> " + roiManager("count") + " ROI(s)");
                                }
                                if (roiManager("count") == 0) {
                                    menuAgain = false;  // nothing left to delete: back to tracing
                                }
                            } else {
                                // NEXT: at least one ROI required
                                if (roiManager("count") > 0) {
                                    tracingDone = true;
                                }
                                menuAgain = false;
                            }
                        }
                    }
                }

                // ---- another Z target on this image? ----
                if (numSlices > 1) {
                    anotherTarget = getBoolean("Add another Z target on image " + num + " ?");
                } else {
                    anotherTarget = false;
                }
            }
            roiCount = roiManager("count");

            title = file;
            // Multi-series file (.lif): each series must have its own output
            // files, otherwise each series overwrites the previous one.
            // "_seriesN" is inserted before the extension.
            if (seriesCount > 1) {
                extPos = lastIndexOf(title, ".");
                if (extPos > 0) {
                    title = substring(title, 0, extPos) + "_series" + s + substring(title, extPos, lengthOf(title));
                } else {
                    title = title + "_series" + s;
                }
            }
            selectImage(id);

            // --------------------------------------------------------
            // MEASUREMENTS: each ROI, on each saved channel,
            // on each slice of its Z target (one row per slice)
            // --------------------------------------------------------
            for (k = 1; k <= nChannels && k <= 5 && k <= nbChannelsRef; k++) {
                if (saveChannels[k - 1]) {
                    for (r = 0; r < roiCount; r++) {
                        // IMPORTANT: roiManager("Select") restores the original
                        // position of the ROI (channel included) -> the channel
                        // and the slice are (re)applied AFTER the selection
                        roiManager("Select", r);
                        Stack.setChannel(k);
                        if (r < 100) {
                            zd = zRoiStart[r];
                            zf = zRoiEnd[r];
                        } else {
                            print("WARNING: ROI " + (r + 1) + " beyond 100: target = whole stack.");
                            zd = 1;
                            zf = numSlices;
                        }
                        for (z = zd; z <= zf; z++) {
                            Stack.setSlice(z);
                            getStatistics(area, mean, min, max, std, histogram); // stats of ROI r, channel k, slice z
                            if (nbMeas < 1000) {
                                mFile[nbMeas] = imageLabel;
                                mChannel[nbMeas] = channelNames[k - 1];
                                mRoi[nbMeas] = r + 1;
                                mSlice[nbMeas] = z;
                                mArea[nbMeas] = area;
                                mMean[nbMeas] = mean;
                                mMin[nbMeas] = min;
                                mMax[nbMeas] = max;
                                nbMeas = nbMeas + 1;
                            }
                            print("Measure " + imageLabel + " channel " + channelNames[k - 1] + " ROI " + (r + 1) + " slice " + z + " : area=" + area + " mean=" + mean);
                        }
                    }
                }
            }

            // --------------------------------------------------------
            // ROI MANAGER: save the cutout
            // (the ROIs are already in the manager, added via ADD;
            //  the zip contains all the ROIs of the image)
            // --------------------------------------------------------
            // First saved channel: destination folder of the ROI zip
            firstSaved = 0;
            for (k = 1; k <= nbChannelsRef; k++) {
                if (saveChannels[k - 1] && firstSaved == 0) {
                    firstSaved = k;
                }
            }
            if (firstSaved > 0) {
                lastDotIndex = lastIndexOf(title, ".");
                if (lastDotIndex != -1) {
                    titleNoExt = substring(title, 0, lastDotIndex);
                } else {
                    titleNoExt = title;
                }
                selectWindow("ROI Manager");
                // v1.0.3: save the zip in EVERY saved channel folder, so that
                // transferring any channel carries its ROI zip
                for (k = 1; k <= nbChannelsRef; k++) {
                    if (saveChannels[k - 1]) {
                        folder = dirOutput + "ManualROIDrawing_" + channelNames[k - 1];
                        if (!File.exists(folder)) {
                            File.makeDirectory(folder);
                        }
                        roiManager("Save", folder + "/" + titleNoExt + "_ManualROIDrawing.zip");
                    }
                }
                close("ROI Manager");
                wait(500);
                selectImage(id);
            }

            // Remove the active selection: otherwise the Duplicate... command
            // would only duplicate the ROI area (cropped images)
            run("Select None");

            // --------------------------------------------------------
            // CHANNEL EXPORT (one TIFF per channel)
            // Naming: base_<Channel>.tif (see the convention in the header)
            // --------------------------------------------------------
            for (k = 1; k <= nChannels && k <= 5 && k <= nbChannelsRef; k++) {
                if (saveChannels[k - 1]) {
                    Stack.setChannel(k);
                    folder = dirOutput + "ManualROIDrawing_" + channelNames[k - 1];
                    if (!File.exists(folder)) {
                        File.makeDirectory(folder);
                    }
                    lastDotIndex = lastIndexOf(title, ".");
                    if (lastDotIndex != -1) {
                        titleNoExt = substring(title, 0, lastDotIndex);
                    } else {
                        titleNoExt = title;
                    }
                    outputName = titleNoExt + "_" + channelNames[k - 1];
                    run("Duplicate...", "title=[dup_temp] duplicate channels=" + k);
                    Overlay.remove();
                    selectWindow("dup_temp");
                    saveAs("Tiff", folder + "/" + outputName + ".tif");
                    close();
                    selectImage(id);
                }
            }

            // end of the series: close the current image
            selectImage(id);
            close();
        }
        Ext.close(); // release the .lif/.czi file
    }
}

// Close the files
run("Close All");

// ============================================================
// EXCEL RECAP EXPORTS (Manual ROI drawing)
// ============================================================
if (namesDefined == 0) {
    exit("No image was processed: nothing to export.");
}

// One table per saved channel: only that channel's measurements
for (k = 1; k <= nbChannelsRef; k++) {
    if (saveChannels[k - 1]) {
        folder = dirOutput + "ManualROIDrawing_" + channelNames[k - 1];
        if (File.exists(folder)) {
            exportChannelRecap(channelNames[k - 1], folder + "/table.xlsx");
        }
    }
}

// Full recap (all channels) in Results
exportChannelRecap("", dirOutput + "table.xlsx");

// ============================================================
// TRANSFER TO RESULTS (input of the quantification step)
// ============================================================
// Choice among the saved channels
nbChoices = 0;
for (k = 0; k < nbChannelsRef; k++) {
    if (saveChannels[k]) {
        nbChoices = nbChoices + 1;
    }
}
if (nbChoices == 0) {
    exit("No channel to save was selected: nothing to transfer.");
}
transferOptions = newArray(nbChoices);
ind = 0;
for (k = 0; k < nbChannelsRef; k++) {
    if (saveChannels[k]) {
        transferOptions[ind] = channelNames[k];
        ind = ind + 1;
    }
}

Dialog.create("Choose the folder to transfer to the working folder");
Dialog.addMessage("Define the folder to transfer:");
Dialog.addChoice("Folder :", transferOptions, transferOptions[0]);
Dialog.show();
transferChoice = Dialog.getChoice();
print(transferChoice);

// Transfer: copies every .tif and .zip of the chosen channel folder
inputFolder = dirOutput + "ManualROIDrawing_" + transferChoice + "/";
outputFolder = dirOutput;
list = getFileList(inputFolder);

for (i = 0; i < list.length; i++) {
    if (endsWith(list[i], ".tif") || endsWith(list[i], ".zip")) {
        sourcePath = inputFolder + list[i];
        destinationPath = outputFolder + list[i];
        File.copy(sourcePath, destinationPath);
        print("File copied: " + list[i]);
    }
}
print("Copy complete.");

} else if (preProcessing == "Weka training") {
    // ========================================================
    // PRE-PROCESSING = WEKA TRAINING: manual annotation of the
    // images of the INPUT folder in the Trainable Weka Segmentation
    // window, accumulation of the data over the images, then
    // training + save of a model/data PAIR (directly usable by the
    // "Weka segmentation" quantification, same pair folder format).
    // ========================================================
    print("Weka training: the whitelisted images of the INPUT folder will be annotated.");

    // Destination of the new pair: <folder>/<pair name>/
    trainingFolder = getDirectory("Choose the folder where to save the new model/data pair");
    if (trainingFolder == "") {
        exit("No training folder selected: macro stopped.");
    }
    Dialog.create("New model/data pair");
    Dialog.addMessage("The pair will be created in:\n" + trainingFolder + "<pair name>/");
    Dialog.addString("Pair name: ", "NewTraining", 30);
    Dialog.show();
    trainPairName = Dialog.getString();
    trainPairName = replace(trainPairName, "/", "-");
    if (trainPairName == "") {
        trainPairName = "NewTraining";
    }
    trainPairFolder = trainingFolder + trainPairName + "/";
    if (!File.exists(trainPairFolder)) {
        File.makeDirectory(trainPairFolder);
    } else {
        print("WARNING: the pair folder already exists - data.arff and classifier.model will be overwritten.");
    }
    trainDataPath = trainPairFolder + "data.arff";
    trainModelPath = trainPairFolder + "classifier.model";
    print("Weka training - pair folder: " + trainPairFolder);

    // The Weka parameters/features are set by the user directly in the
    // TWS window (Settings button), no macro dialog. IMPORTANT: keep
    // the same settings during the whole training: the accumulated data
    // must stay consistent from one image to the next (TWS forces the
    // consistency of the loaded data with the current settings).
    print("Weka training: set the features in the TWS Settings window BEFORE the first traces, then keep them unchanged.");

    // Annotation loop over the whitelisted images of the INPUT folder
    trainFileList = getFileList(dirInput);
    dataAccumulated = 0;
    trainingStopped = false;
    for (it = 0; it < lengthOf(trainFileList) && !trainingStopped; it++) {
        if (isNonImage(trainFileList[it])) {
            print("File ignored: " + trainFileList[it]);
        } else {
            print("Weka training - opening: " + dirInput + trainFileList[it]);
            run("Bio-Formats Importer", "open=[" + dirInput + trainFileList[it] + "] color mode=Default view=Hyperstack stack_order=XYCZT");
            run("Trainable Weka Segmentation");
            // poll the TWS window (it can be slow to appear)
            wekaWinT = "";
            for (attempt = 0; attempt < 30 && wekaWinT == ""; attempt++) {
                wekaWinT = getWekaWindowTitle();
                if (wekaWinT == "") {
                    if (attempt % 5 == 4) print("Waiting for Trainable Weka Segmentation window (" + ((attempt + 1) * 2) + " s)...");
                    wait(2000);
                }
            }
            if (wekaWinT == "") {
                print("ERROR: no Trainable Weka Segmentation window found after 60 s - file skipped: " + trainFileList[it]);
                showMessage("No Trainable Weka Segmentation window found after 60 s.\nFile skipped: " + trainFileList[it]);
                run("Close All");
            } else {
                selectWindow(wekaWinT);
                wait(1200);
                // load the data accumulated on the previous images
                // (the settings must stay identical, TWS forces the
                //  consistency of the loaded data with the current settings)
                if (dataAccumulated == 1) {
                    call("trainableSegmentation.Weka_Segmentation.loadData", trainDataPath);
                    wait(1200);
                }
                // manual annotation: the user draws the traces with the
                // TWS tools; the GUI can also be used to train + check
                // the overlay at any moment
                waitForUser("TRAINING - image " + trainFileList[it] + "\n\nSet the features with the TWS Settings button (BEFORE the first traces, then unchanged).\nAnnotate the classes with the TWS tools (Add to class 1, 2, ...).\nYou can click 'Train classifier' and check the overlay at any time.\nClick OK when the annotations of this image are finished.");
                // save the accumulated data (previous + this image)
                call("trainableSegmentation.Weka_Segmentation.saveData", trainDataPath);
                wait(1200);
                dataAccumulated = 1;
                print("Weka training - data saved after " + trainFileList[it]);

                // next image or stop?
                Dialog.create("Weka training");
                Dialog.addMessage("Image done: " + trainFileList[it] + "\n" + (it + 1) + "/" + lengthOf(trainFileList) + " file(s).");
                Dialog.addRadioButtonGroup("Next:", newArray("Next image", "Stop training (train + save the model)"), 1, 2, "Next image");
                Dialog.show();
                if (Dialog.getRadioButton() == "Stop training (train + save the model)") {
                    trainingStopped = true; // keep the TWS window open: it holds ALL the data
                } else {
                    // "Next": close for the next image, UNLESS no more
                    // whitelisted image remains: the TWS window is then
                    // kept open for the final training (same as "Stop")
                    imagesRemaining = false;
                    for (next = it + 1; next < lengthOf(trainFileList); next++) {
                        if (!isNonImage(trainFileList[next])) {
                            imagesRemaining = true;
                        }
                    }
                    if (imagesRemaining) {
                        close(wekaWinT);
                        wait(500);
                        run("Close All");
                    } else {
                        print("Weka training: last image - the final training starts now.");
                        trainingStopped = true;
                    }
                }
            }
        }
    }

    // Final training + save, in the last TWS window (it holds ALL the
    // accumulated data: loaded data + the traces of the last image)
    if (dataAccumulated == 1) {
        wekaWinT = getWekaWindowTitle();
        if (wekaWinT != "") {
            selectWindow(wekaWinT);
            print("Weka training: training the classifier on all the accumulated data...");
            call("trainableSegmentation.Weka_Segmentation.trainClassifier");
            waitForUser("The classifier is being trained...\n\nWait until the TWS window is active again (buttons re-enabled, message in the Log).\nClick OK ONLY when the training is finished.");
            call("trainableSegmentation.Weka_Segmentation.saveClassifier", trainModelPath);
            wait(1200);
            if (File.exists(trainModelPath)) {
                print("Weka training - classifier saved: " + trainModelPath);
            } else {
                print("ERROR: the classifier file was NOT created: " + trainModelPath);
                showMessage("The classifier file was not created (training probably not finished).\n\nClick the TWS 'Train classifier' button, wait for the end of the training,\nthen use the TWS 'Save classifier' button and save it as:\n\n" + trainModelPath);
            }
            call("trainableSegmentation.Weka_Segmentation.saveData", trainDataPath);
            wait(1200);
            print("Weka training DONE - pair saved in " + trainPairFolder);
            print("  - classifier: " + trainModelPath);
            print("  - data: " + trainDataPath);
            print("The pair is directly usable by the 'Weka segmentation' quantification.");

            // Weka evaluation tools (cross-validation, confusion matrix...)
            Dialog.create("Weka evaluation");
            Dialog.addMessage("Open the Weka analysis tools on the training data?\n(cross-validation, confusion matrix, precision/recall per class)");
            Dialog.addRadioButtonGroup("Open Weka tools?", newArray("Yes", "No"), 1, 2, "Yes");
            Dialog.show();
            if (Dialog.getRadioButton() == "Yes") {
                call("trainableSegmentation.Weka_Segmentation.launchWeka");
                print("Weka tools opened: Explorer > Classify > Choose (RandomForest) > Cross-validation (10 folds) > Start.");
                print("Look at: correctly classified %, kappa, confusion matrix, precision/recall per class (Details output).");
            }
            close(wekaWinT);
        } else {
            print("ERROR: no TWS window available for the final training - model not saved.");
        }
    } else {
        print("Weka training: no annotation was saved - no model created.");
    }

} else if (preProcessing == "Image review") {
    // ========================================================
    // PRE-PROCESSING = IMAGE REVIEW (P1-b): open ALL the images
    // of the INPUT folder (optional autoscale), extract channel
    // names + acquisition metadata (keyword-based best effort:
    // every matched key is printed in the Log for calibration),
    // build and OPEN an observation Excel (one row per image x
    // channel + an Observation column), then after the user's OK
    // capture the Brightness/Contrast values of the still-open
    // images into a second Excel (the observation file is open in
    // Excel and therefore locked).
    // ========================================================
    print("Image review: opening all the images of the INPUT folder.");
    Dialog.create("Image review");
    Dialog.addRadioButtonGroup("Apply autoscale at opening?", newArray("Yes", "No"), 1, 2, "Yes");
    Dialog.show();
    autoScaleReview = Dialog.getRadioButton();
    extractMetaReview = "Yes";   // metadata are ALWAYS extracted: the extraction is
    // free (the metadata are already loaded for the channel names) and they document the
    // review. Power users: set to "No" here to skip the metadata columns.

    reviewFileList = getFileList(dirInput);
    // storage: one row per image x channel
    revRows = 0;
    revFile = newArray(1000);
    revChannel = newArray(1000);
    revDevice = newArray(1000);
    revDate = newArray(1000);
    revObjective = newArray(1000);
    revIntensity = newArray(1000);
    revAcqTime = newArray(1000);
    revTitles = newArray(200);
    revTitlesChannels = newArray(200);
    nbRevImages = 0;

    for (it = 0; it < lengthOf(reviewFileList); it++) {
        if (isNonImage(reviewFileList[it])) {
            print("File ignored: " + reviewFileList[it]);
        } else {
            run("Bio-Formats Importer", "open=[" + dirInput + reviewFileList[it] + "] color mode=Default view=Hyperstack stack_order=XYCZT");
            reviewTitle = getTitle();
            getDimensions(wRev, hRev, nChRev, nZRev, nTRev);
            if (nChRev < 1) nChRev = 1;
            if (nChRev > 5) nChRev = 5;
            revTitles[nbRevImages] = reviewTitle;
            revTitlesChannels[nbRevImages] = nChRev;
            nbRevImages++;
            print("Image review: opened " + reviewTitle + " (" + nChRev + " channel(s))");

            infoRev = getMetadata("Info");

            // ---- acquisition metadata: EXACT KEYS per format (calibrated
            // on real CZI/ND/LIF files), generic keyword scan as fallback.
            // CZI (ZEN):
            //   Information|Instrument|Microscope|Name        -> model
            //   Information|Image|AcquisitionDateAndTime      -> date
            //   Information|Instrument|Objective|Name         -> objective
            //   ...Track|Channel|...|ExposureTime #N          -> exposure/channel
            //   ...ParameterCollection|Intensity #N           -> intensity/channel
            // ND (MetaMorph):
            //   acquisition-time-local / DateTime             -> date
            //   Ti Objective                                   -> objective
            //   Exposure Time (global)                         -> exposure
            //   Laser_Intensity_Spinning<line>                 -> intensity (line
            //     matched from the channel name, ex. 488/561)
            // LIF (Leica):
            //   ...ATLConfocalSettingDefinition #0|MicroscopeModel -> model
            //   ...ATLConfocalSettingDefinition #0|ObjectiveName  -> objective
            //   (no date/per-channel intensity in the sample files -> left empty)
            // ----
            metaModelRev = "";
            metaDateRev = "";
            metaObjectiveRev = "";
            if (extractMetaReview == "Yes") {
                // exact keys, in order of reliability
                metaModelRev = readMetaKey(infoRev, "Information|Instrument|Microscope|Name");          // CZI
                if (metaModelRev == "") metaModelRev = readMetaKey(infoRev, "ATLConfocalSettingDefinition #0|MicroscopeModel"); // LIF
                metaDateRev = readMetaKey(infoRev, "Information|Image|AcquisitionDateAndTime");          // CZI
                if (metaDateRev == "") metaDateRev = readMetaKey(infoRev, "acquisition-time-local");     // ND
                if (metaDateRev == "") metaDateRev = readMetaKey(infoRev, "DateTime");                   // ND
                metaObjectiveRev = readMetaKey(infoRev, "Information|Instrument|Objective|Name");        // CZI
                if (metaObjectiveRev == "") metaObjectiveRev = readMetaKey(infoRev, "Ti Objective");        // ND
                if (metaObjectiveRev == "") metaObjectiveRev = readMetaKey(infoRev, "ATLConfocalSettingDefinition #0|ObjectiveName"); // LIF
                // generic keyword scan as fallback (first match wins)
                segmentsRev = split(infoRev, "\n");
                if (lengthOf(segmentsRev) <= 1) segmentsRev = split(infoRev, " \\| ");
                nbDebugRev = 0;
                for (jr = 0; jr < lengthOf(segmentsRev); jr++) {
                    segRev = segmentsRev[jr];
                    eqPosRev = indexOf(segRev, " = ");
                    if (eqPosRev > 0) {
                        keyRev = trim(substring(segRev, 0, eqPosRev));
                        valueRev = trim(substring(segRev, eqPosRev + 3, lengthOf(segRev)));
                        lkeyRev = toLowerCase(keyRev);
                        if (nbRevImages == 1 && nbDebugRev < 100 &&
                            (indexOf(lkeyRev, "model") >= 0 || indexOf(lkeyRev, "date") >= 0 ||
                             indexOf(lkeyRev, "objective") >= 0 || indexOf(lkeyRev, "exposure") >= 0 ||
                             indexOf(lkeyRev, "intensity") >= 0)) {
                            print("REVIEW META KEY: [" + keyRev + "] = [" + valueRev + "]");
                            nbDebugRev++;
                        }
                        if (metaModelRev == "" && indexOf(lkeyRev, "microscopemodel") >= 0) metaModelRev = valueRev;
                        if (metaDateRev == "" && indexOf(lkeyRev, "acquisitiondate") >= 0) metaDateRev = valueRev;
                        if (metaObjectiveRev == "" && indexOf(lkeyRev, "objectivename") >= 0) metaObjectiveRev = valueRev;
                    }
                }
                if (nbRevImages == 1) {
                    print("REVIEW META - model: [" + metaModelRev + "] date: [" + metaDateRev + "] objective: [" + metaObjectiveRev + "]");
                }
            }

            // ---- channel names: same families as the Manual ROI drawing detection ----
            channelNamesRev = newArray(5);
            for (kr = 0; kr < 5; kr++) {
                channelNamesRev[kr] = "";
            }
            nbFoundRev = 0;
            if (indexOf(infoRev, "<Channel") >= 0) {
                // OME-XML
                posRev = 0;
                counterRev = 0;
                while (counterRev < nChRev) {
                    pRev = indexOf(infoRev, "<Channel", posRev);
                    if (pRev == -1) break;
                    endRev = indexOf(infoRev, ">", pRev);
                    if (endRev == -1) break;
                    blockRev = substring(infoRev, pRev, endRev);
                    chNameRev = "";
                    namePosRev = indexOf(blockRev, "Name=\"");
                    if (namePosRev >= 0) {
                        quotePosRev = indexOf(blockRev, "\"", namePosRev + 6);
                        if (quotePosRev > namePosRev + 6) chNameRev = substring(blockRev, namePosRev + 6, quotePosRev);
                    }
                    if (chNameRev == "") {
                        namePosRev = indexOf(blockRev, "Fluor=\"");
                        if (namePosRev >= 0) {
                            quotePosRev = indexOf(blockRev, "\"", namePosRev + 7);
                            if (quotePosRev > namePosRev + 7) chNameRev = substring(blockRev, namePosRev + 7, quotePosRev);
                        }
                    }
                    if (counterRev < 5) channelNamesRev[counterRev] = chNameRev;
                    if (chNameRev != "") nbFoundRev++;
                    posRev = endRev;
                    counterRev++;
                }
            } else {
                segmentsRev2 = split(infoRev, "\n");
                if (lengthOf(segmentsRev2) <= 1) segmentsRev2 = split(infoRev, " \\| ");
                // numbered keys "...Channel|Name #N = ..." (ZEN/CZI)
                for (jr2 = 0; jr2 < lengthOf(segmentsRev2); jr2++) {
                    segRev2 = segmentsRev2[jr2];
                    eqPosRev2 = indexOf(segRev2, " = ");
                    if (eqPosRev2 > 0) {
                        keyRev2 = trim(substring(segRev2, 0, eqPosRev2));
                        valueRev2 = trim(substring(segRev2, eqPosRev2 + 3, lengthOf(segRev2)));
                        if (matches(keyRev2, ".*[Nn]ame( #[0-9]+)$") || matches(keyRev2, ".*[Dd]ye( #[0-9]+)$")) {
                            hashPosRev2 = lastIndexOf(keyRev2, "#");
                            if (hashPosRev2 >= 0) {
                                chanIndexRev2 = parseInt(substring(keyRev2, hashPosRev2 + 1, lengthOf(keyRev2)));
                                if (chanIndexRev2 >= 1 && chanIndexRev2 <= 5) {
                                    // NOTE: && does NOT short-circuit in the ImageJ macro
                                    // language -> the array access must be in a NESTED if,
                                    // otherwise keys with a number > 5 crash the macro
                                    if (lengthOf(channelNamesRev[chanIndexRev2 - 1]) == 0) {
                                        channelNamesRev[chanIndexRev2 - 1] = valueRev2;
                                        nbFoundRev++;
                                    }
                                }
                            }
                        }
                    }
                }
                // MetaMorph/ND: "WaveName<N> = ..."
                if (nbFoundRev == 0) {
                    for (kr = 1; kr <= nChRev; kr++) {
                        keyRevW = "WaveName" + kr + " = ";
                        posRevW = indexOf(infoRev, keyRevW);
                        if (posRevW >= 0) {
                            endRevW = indexOf(infoRev, "\n", posRevW + lengthOf(keyRevW));
                            if (endRevW == -1) endRevW = lengthOf(infoRev);
                            chNameRev = replace(trim(substring(infoRev, posRevW + lengthOf(keyRevW), endRevW)), "\"", "");
                            if (lengthOf(chNameRev) > 0) {
                                channelNamesRev[kr - 1] = chNameRev;
                                nbFoundRev++;
                            }
                        }
                    }
                }
                // Leica LIF: "...ChannelName" / "...DyeName" in order
                if (nbFoundRev == 0) {
                    for (jr3 = 0; jr3 < lengthOf(segmentsRev2) && nbFoundRev < nChRev; jr3++) {
                        segRev3 = segmentsRev2[jr3];
                        eqPosRev3 = indexOf(segRev3, " = ");
                        if (eqPosRev3 > 0) {
                            keyRev3 = trim(substring(segRev3, 0, eqPosRev3));
                            lkeyRev3 = toLowerCase(keyRev3);
                            if (endsWith(lkeyRev3, "channelname") || endsWith(lkeyRev3, "dyename")) {
                                valueRev3 = trim(substring(segRev3, eqPosRev3 + 3, lengthOf(segRev3)));
                                if (startsWith(valueRev3, "Leica/")) valueRev3 = substring(valueRev3, 7, lengthOf(valueRev3));
                                valueRev3 = replace(valueRev3, "/", "-");
                                if (lengthOf(valueRev3) > 0 && nbFoundRev < 5) {
                                    channelNamesRev[nbFoundRev] = valueRev3;
                                    nbFoundRev++;
                                }
                            }
                        }
                    }
                }
            }
            for (kr = 0; kr < 5; kr++) {
                channelNamesRev[kr] = replace(channelNamesRev[kr], "/", "-");
                if (lengthOf(channelNamesRev[kr]) == 0) channelNamesRev[kr] = "C" + (kr + 1);
            }

            // ---- rows (one per channel) ----
            for (kr = 1; kr <= nChRev; kr++) {
                revFile[revRows] = reviewTitle;
                revChannel[revRows] = channelNamesRev[kr - 1];
                revDevice[revRows] = metaModelRev;
                revDate[revRows] = metaDateRev;
                revObjective[revRows] = metaObjectiveRev;
                revIntensity[revRows] = "";
                revAcqTime[revRows] = "";
                if (extractMetaReview == "Yes") {
                    // per-channel numbered keys (CZI: "ExposureTime #N", "Intensity #N")
                    revIntensity[revRows] = readChannelMeta(infoRev, "intensity", kr);
                    revAcqTime[revRows] = readChannelMeta(infoRev, "exposuretime", kr);
                    // ND fallback: global exposure, laser line intensity matched
                    // from the channel name (ex. "Simple 525/45 488" -> 488)
                    if (revAcqTime[revRows] == "") {
                        revAcqTime[revRows] = readMetaKey(infoRev, "Exposure Time");
                    }
                    if (revIntensity[revRows] == "") {
                        chNameK = channelNamesRev[kr - 1];
                        laserLines = newArray("405", "488", "561", "642");
                        for (li = 0; li < 4; li++) {
                            if (indexOf(chNameK, laserLines[li]) >= 0) {
                                revIntensity[revRows] = readMetaKey(infoRev, "Laser_Intensity_Spinning" + laserLines[li]);
                            }
                        }
                    }
                }
                revRows++;
            }

            // ---- autoscale ----
            if (autoScaleReview == "Yes") {
                run("Enhance Contrast...", "saturated=0.35 normalize process_all");
            }
        }
    }

    print("Image review: " + nbRevImages + " image(s) open (" + revRows + " row(s)).");
    if (nbRevImages == 0) {
        exit("No image was opened.");
    }

    // ---- observation Excel: built and OPENED ----
    run("Clear Results");
    for (rr = 0; rr < revRows; rr++) {
        setResult("Date", rr, revDate[rr]);
        setResult("Device", rr, revDevice[rr]);
        setResult("Objective", rr, revObjective[rr]);
        setResult("File", rr, revFile[rr]);
        setResult("Channel", rr, revChannel[rr]);
        setResult("Intensity", rr, revIntensity[rr]);
        setResult("AcqTime", rr, revAcqTime[rr]);
        setResult("Observation", rr, "");
    }
    updateResults();
    exportResultsTable(dirOutput + "ImageReview_Observations.xlsx");
    print("Image review: observation Excel created - it will now open in Excel.");
    print("REMEMBER: keep the Excel open while reviewing (the B/C values will be written to a separate file).");
    exec("cmd", "/c", "start", "", dirOutput + "ImageReview_Observations.xlsx");

    // Brightness/Contrast tool available for the user
    run("Brightness/Contrast...");

    waitForUser("IMAGE REVIEW\n\nAll the images are open, the observation Excel too.\n\n- Adjust Brightness/Contrast where needed\n- Fill the Observation column in Excel\n- Closed images cannot have their B/C captured\n\nClick OK when the review is finished.");

    // ---- B/C capture on the still-open images ----
    run("Clear Results");
    openTitles = getList("image.titles");
    rr = 0;
    for (to = 0; to < lengthOf(openTitles); to++) {
        if (!isOutput(openTitles[to])) {
            selectWindow(openTitles[to]);
            getDimensions(wTo, hTo, nChTo, nZTo, nTTo);
            if (nChTo < 1) nChTo = 1;
            for (kr = 1; kr <= nChTo; kr++) {
                Stack.setChannel(kr);
                // getMinAndMax (older and universal): getDisplayRangeMin/Max
                // do not exist in this ImageJ version
                getMinAndMax(bcMinRev, bcMaxRev);
                setResult("File", rr, openTitles[to]);
                bcChannelName = revChannelName(openTitles[to], kr);
                setResult("Channel", rr, bcChannelName);
                setResult("B/C Min", rr, bcMinRev);
                setResult("B/C Max", rr, bcMaxRev);
                rr++;
            }
        }
    }
    updateResults();
    exportResultsTable(dirOutput + "ImageReview_BC.xlsx");
    print("Image review: B/C values saved (" + rr + " row(s)) - closing the images.");
    run("Close All");

} else {
    // ========================================================
    // PRE-PROCESSING = None: NO transfer, the OUTPUT folder is
    // used as it is. Put the images to quantify in the OUTPUT
    // folder BEFORE running the macro. This avoids mixing raw
    // images with the Manual ROI drawing outputs of a previous run
    // (e.g. Manual ROI Drawing alone, then None + Weka).
    // ========================================================
    print("Pre-processing: none - no transfer, the OUTPUT folder is used as it is.");
    print("The images to quantify must ALREADY be in the OUTPUT folder: " + dirOutput);
    nbOutputImages = 0;
    list = getFileList(dirOutput);
    for (i = 0; i < lengthOf(list); i++) {
        if (!isNonImage(list[i]) && !isOutput(list[i])) {
            nbOutputImages = nbOutputImages + 1;
        }
    }
    print("Image files found in the OUTPUT folder (before quantification): " + nbOutputImages);
    if (nbOutputImages == 0) {
        print("WARNING: no image file in the OUTPUT folder. If quantification is enabled, nothing will be quantified.");
    }
}

// ============================================================
// QUANTIFICATION BLOCK
// ============================================================
if (quantification == "Weka segmentation" || quantification == "Weka 3D_alpha") {

// Memory cleanup (also closes the windows left by the pre-processing step)
run("Close All");
run("Clear Results");
clearRoiManager(); // empties the ROI Manager if needed (survives window closing)
close("ROI Manager");
run("Set Measurements...", "area mean min max display redirect=None decimal=5");

// Paths
dirRes = dirOutput;  // images to segment + all outputs

filelist = getFileList(dirRes);
numFile = lengthOf(filelist);

// ------------------------------------------------------------
// WEKA TRAINING FOLDER (chosen by the user): one subfolder per
// model/data PAIR -> a wrong classifier/data association is impossible.
// Expected structure:
//   <folder>/PairName1/xxx.model + yyy.arff
//   <folder>/PairName2/xxx.model + yyy.arff
// Loaded from the settings file when available and still valid.
// ------------------------------------------------------------
if (settingsLoaded == 1) {
	dirWekaRoot = readSetting("weka_folder");
	if (dirWekaRoot == "" || !File.exists(dirWekaRoot)) {
		print("WARNING: saved Weka training folder not found: " + dirWekaRoot);
		settingsLoaded = 0;
	}
}
if (settingsLoaded == 0) {
	dirWekaRoot = getDirectory("Choose the Weka training folder (one subfolder per model/data pair)");
}
if (dirWekaRoot == "") {
	exit("No Weka training folder selected: macro stopped.");
}
print("Weka training folder: " + dirWekaRoot);

// Enumerate the valid pairs: a subfolder is valid if it contains
// at least one .model AND one .arff (others are ignored with a Log trace)
wekaAllFiles = getFileList(dirWekaRoot);
nbPairs = 0;
pairNames = newArray(100);
for (i = 0; i < lengthOf(wekaAllFiles); i++) {
	if (endsWith(wekaAllFiles[i], "/")) {
		pairContents = getFileList(dirWekaRoot + wekaAllFiles[i]);
		aModel = false;
		aArff = false;
		for (j = 0; j < lengthOf(pairContents); j++) {
			if (endsWith(toLowerCase(pairContents[j]), ".model")) aModel = true;
			if (endsWith(toLowerCase(pairContents[j]), ".arff")) aArff = true;
		}
		if (aModel && aArff) {
			pairNames[nbPairs] = substring(wekaAllFiles[i], 0, lengthOf(wekaAllFiles[i]) - 1); // strip "/"
			nbPairs++;
		} else {
			print("WARNING: subfolder ignored (needs one .model AND one .arff): " + wekaAllFiles[i]);
		}
	}
}
if (nbPairs == 0) {
	exit("No valid model/data pair found in " + dirWekaRoot + "\nEach subfolder must contain one .model and one .arff file.");
}
pairOptions = newArray(nbPairs);
for (p = 0; p < nbPairs; p++) {
	pairOptions[p] = pairNames[p];
}

// Settings loaded? Check that the saved pair still exists
if (settingsLoaded == 1) {
	savedPair = readSetting("weka_pair");
	if (!valueInList(savedPair, pairOptions)) {
		print("WARNING: saved model/data pair not found: " + savedPair);
		settingsLoaded = 0;
	}
}

if (settingsLoaded == 0) {
	// Startup settings dialog (ONCE for the whole batch) ****************
	Dialog.create("Weka batch settings");
	Dialog.addChoice("Model/data pair: ", pairOptions);
	Dialog.addRadioButtonGroup("Threshold type?", newArray("Auto", "Manual (per image)"), 1, 2, "Auto");
	Dialog.addChoice("Auto threshold method: ", newArray("Intermodes", "Default", "Huang", "Li", "MaxEntropy", "Mean", "MinError", "Minimum", "Moments", "Otsu", "Percentile", "RenyiEntropy", "Shanbhag", "Triangle", "Yen"), "Intermodes");
	Dialog.addRadioButtonGroup("Set Analyze Particles parameters?", newArray("Yes", "No"), 1, 2, "No");
	Dialog.addNumber("Minimum size: ", 0.5);
	Dialog.addNumber("Maximum size: ", 1.5);
	Dialog.addNumber("Minimum circularity: ", 0.4);
	Dialog.addNumber("Maximum circularity: ", 1.0);
	Dialog.addChoice("Show: ", newArray("Masks", "Outlines", "Ellipses", "Overlay", "Count Masks", "Bare Outlines", "Nothing"));
	if (quantification == "Weka segmentation") {
		// v1.0.1: the class order of the probability map stack depends on the
		// model; the slice carrying the class of interest may not be the first
		Dialog.addNumber("Probability map slice to quantify: ", 1);
	}
	if (quantification == "Weka 3D_alpha") {
		// only shown in 3D mode (irrelevant in 2D)
		Dialog.addRadioButtonGroup("Exclude objects touching the stack edges?", newArray("Yes", "No"), 1, 2, "Yes");
	}
	Dialog.show();
	pairChoose = Dialog.getChoice();
	thresholdChoice = Dialog.getRadioButton();
	thresholdMethod = Dialog.getChoice(); // used only in "Auto" mode, Intermodes by default
	particlesChoice = Dialog.getRadioButton();
	// Force "." as decimal separator (a French comma would break the command string)
	minSize = replace("" + Dialog.getNumber(), ",", ".");
	maxSize = replace("" + Dialog.getNumber(), ",", ".");
	minCirc = replace("" + Dialog.getNumber(), ",", ".");
	maxCirc = replace("" + Dialog.getNumber(), ",", ".");
	showOption = Dialog.getChoice();
	if (quantification == "Weka segmentation") {
		// v1.0.1: read right after "Show" (dialog order)
		probSlice = Dialog.getNumber();
		if (probSlice < 1) {
			probSlice = 1;
		}
	} else {
		probSlice = 1; // option unused by the 3D path
	}
	if (quantification == "Weka 3D_alpha") {
		exclude3D = Dialog.getRadioButton();
	} else {
		exclude3D = "Yes";
	}
} else {
	// Settings loaded and pair valid: restore the Weka settings
	pairChoose = savedPair;
	thresholdChoice = readSetting("threshold_type");
	thresholdMethod = readSetting("threshold_method");
	particlesChoice = readSetting("particles_choice");
	minSize = replace(readSetting("min_size"), ",", ".");
	maxSize = replace(readSetting("max_size"), ",", ".");
	minCirc = replace(readSetting("min_circ"), ",", ".");
	maxCirc = replace(readSetting("max_circ"), ",", ".");
	showOption = readSetting("show");
	// Sanity checks: fall back to the defaults on any invalid value
	if (thresholdChoice != "Auto" && thresholdChoice != "Manual (per image)") thresholdChoice = "Auto";
	if (!valueInList(thresholdMethod, newArray("Intermodes", "Default", "Huang", "Li", "MaxEntropy", "Mean", "MinError", "Minimum", "Moments", "Otsu", "Percentile", "RenyiEntropy", "Shanbhag", "Triangle", "Yen"))) thresholdMethod = "Intermodes";
	if (particlesChoice != "Yes" && particlesChoice != "No") particlesChoice = "No";
	if (minSize == "") minSize = "0.5";
	if (maxSize == "") maxSize = "1.5";
	if (minCirc == "") minCirc = "0.4";
	if (maxCirc == "") maxCirc = "1.0";
	if (!valueInList(showOption, newArray("Masks", "Outlines", "Ellipses", "Overlay", "Count Masks", "Bare Outlines", "Nothing"))) showOption = "Masks";
	exclude3D = readSetting("exclude_edges_3d");
	if (exclude3D != "Yes" && exclude3D != "No") exclude3D = "Yes";
	// v1.0.1: probability map slice (absent in v1.0.0 settings files = default 1)
	probSliceSetting = readSetting("weka_slice");
	probSlice = 1;
	if (probSliceSetting != "") {
		probSlice = parseInt(probSliceSetting);
	}
	if (probSlice < 1) {
		probSlice = 1;
	}
	print("Weka settings loaded from file.");
}

// Resolve the .model and .arff files inside the selected pair folder
pairFolder = dirWekaRoot + pairChoose + "/";
pairContents = getFileList(pairFolder);
modelChosen = "";
dataChosen = "";
nbModels = 0;
nbArffs = 0;
for (j = 0; j < lengthOf(pairContents); j++) {
	if (endsWith(toLowerCase(pairContents[j]), ".model")) {
		nbModels++;
		if (modelChosen == "") modelChosen = pairContents[j];
	}
	if (endsWith(toLowerCase(pairContents[j]), ".arff")) {
		nbArffs++;
		if (dataChosen == "") dataChosen = pairContents[j];
	}
}
if (nbModels > 1) print("WARNING: several .model files in the pair folder, using: " + modelChosen);
if (nbArffs > 1) print("WARNING: several .arff files in the pair folder, using: " + dataChosen);
modelPath = pairFolder + modelChosen;
dataPath = pairFolder + dataChosen;
print("Weka pair: " + pairChoose + " | classifier: " + modelChosen + " | data: " + dataChosen + " | probability map slice: " + probSlice);

// Global summary table (accumulated over the whole batch)
maxRows = 10000;
gFile = newArray(maxRows);
gThrMethod = newArray(maxRows);
gThrMin = newArray(maxRows);
gThrMax = newArray(maxRows);
gWekaPair = newArray(maxRows);
gWekaModel = newArray(maxRows);
gWekaData = newArray(maxRows);
gWekaVersion = newArray(maxRows);
gRoi = newArray(maxRows);
gManualRoi = newArray(maxRows);
gArea = newArray(maxRows);
gMean = newArray(maxRows);
gMin = newArray(maxRows);
gMax = newArray(maxRows);
nbRows = 0;
nbProcessed = 0;
nbNoObject = 0;

// 3D alpha: global summary arrays (one row per 3D object)
g3File = newArray(maxRows);
g3Obj = newArray(maxRows);
g3Vol = newArray(maxRows);
g3NNd = newArray(maxRows);
g3NNo = newArray(maxRows);
nbRows3D = 0;
nbTotal3DObjects = 0;

// Main loop (Weka) ****************************************************
// NOTE: every whitelisted image file of Results is processed, whatever its
// format (.tif Manual ROI drawing outputs, or raw .czi/.lif/... files transferred
// by the "None" pre-processing mode). Multi-series raw files: only the
// series opened by the Bio-Formats default import is processed (the
// Manual ROI drawing mode outputs one single-series file per series, so this only
// concerns the "None" mode).
for (i = 0; i < numFile; i++) {
	file = filelist[i];
	if (!isNonImage(file) && !isOutput(file)) {
		print("Processing: " + dirRes + file);
		nbProcessed++;

		// Base name: strip the extension, strip legacy "-Modif" suffix
		extPos = lastIndexOf(file, ".");
		base = substring(file, 0, extPos);
		if (endsWith(base, "-Modif")) base = substring(base, 0, lengthOf(base) - 6);

		// --- Import image (Bio-Formats) ---
		run("Bio-Formats Importer", "open=[" + dirRes + file + "] color mode=Default rois_import=[ROI manager] view=Hyperstack stack_order=XYCZT");
		imgTitle = getTitle();
		nzOriginal = nSlices; // Z slices of the original image (used by the 3D path)

		// --- Trainable Weka Segmentation ---
		run("Trainable Weka Segmentation");
		// The TWS window can be slow to appear on large images (>1024 px):
		// poll for up to 60 s instead of checking once
		wekaWin = "";
		for (attempt = 0; attempt < 30 && wekaWin == ""; attempt++) {
			wekaWin = getWekaWindowTitle();
			if (wekaWin == "") {
				if (attempt % 5 == 4) print("Waiting for Trainable Weka Segmentation window (" + ((attempt + 1) * 2) + " s)...");
				wait(2000);
			}
		}
		if (wekaWin == "") {
			print("ERROR: no Trainable Weka Segmentation window found after 60 s (active window: \"" + getInfo("window.title") + "\") - file skipped: " + file);
			showMessage("No Trainable Weka Segmentation window found after 60 s.\nActive window: " + getInfo("window.title") + "\nFile skipped: " + file + "\nCheck the Log and the TWS plugin.");
			run("Close All");
		} else {
		selectWindow(wekaWin);
		wekaVersion = substring(wekaWin, lengthOf("Trainable Weka Segmentation ")); // e.g. "v4.0.0"
		wait(1200);
		call("trainableSegmentation.Weka_Segmentation.loadClassifier", modelPath);
		wait(1200);
		call("trainableSegmentation.Weka_Segmentation.loadData", dataPath);
		wait(1200);

		// Probability maps + save (full map, before Clear Outside)
		selectWindow(wekaWin);
		call("trainableSegmentation.Weka_Segmentation.getProbability");
		selectWindow("Probability maps");
		saveAs("tiff", dirRes + base + "_Probability maps"); // green background map

		// Close the Weka window
		close(wekaWin);

		// --- Apply Manual ROI drawing ROI (Clear Outside) on the probability map ---
		// v1.0.2: the ROI zip is saved under the ORIGINAL image name (no channel
		// suffix), while the transferred image carries one: e.g. image
		// "Snap-45868_EGFP.tif" with zip "Snap-45868_ManualROIDrawing.zip".
		// If the direct name is not found, fall back to any
		// <X>_ManualROIDrawing.zip where the image base starts with "X_".
		roiZip = dirRes + base + "_ManualROIDrawing.zip";
		if (!File.exists(roiZip)) {
			listRz = getFileList(dirRes);
			for (q = 0; q < lengthOf(listRz); q++) {
				if (endsWith(listRz[q], "_ManualROIDrawing.zip")) {
					rzBase = substring(listRz[q], 0, lengthOf(listRz[q]) - lengthOf("_ManualROIDrawing.zip"));
					if (startsWith(base, rzBase + "_")) {
						roiZip = dirRes + listRz[q];
						print("ROI zip matched by image name prefix: " + listRz[q]);
						q = lengthOf(listRz);
					}
				}
			}
		}
		clearRoiManager(); // do not keep ROIs of the previous image
		roiApplied = 0;
		if (File.exists(roiZip)) {
			roiManager("Open", roiZip);
			nbCellRoi = roiManager("count");
			if (nbCellRoi > 0) {
				roiApplied = 1;
				// the probability map window is ACTIVE here, but saveAs has
				// RENAMED it to "<base>_Probability maps": never select it by
				// title, come back by window ID
				probWinId = getImageID();
				// v1.0.3: label image (traced cell ROI i filled with value i) used for
				// (a) the union selection that clears outside every traced ROI,
				// (b) the "Manual ROI" attribution of each detected object
				lblW = getWidth();
				lblH = getHeight();
				// 8-bit label image: the Fill of a gray value 1..255 writes it
				// EXACTLY (on 16-bit it would be scaled x257: 1 -> 257, 2 -> 514)
				newImage("SQ_cell_labels", "8-bit black", lblW, lblH, 1);
				lblId = getImageID();
				for (lblR = 0; lblR < nbCellRoi; lblR++) {
					roiManager("Select", lblR);
					setForegroundColor(lblR + 1, lblR + 1, lblR + 1);
					run("Fill");
				}
				// restore the default foreground: roiManager("Draw") later draws
				// the _CountSummary outlines with it (v1.0.3 hotfix: the CountSummary
				// turned black when the gray label values were left in place)
				setForegroundColor(255, 255, 255);
				// union of every traced ROI (single path: works for 1 or several)
				setThreshold(1, 255);
				run("Create Selection");
				roiManager("Add"); // union ROI = index nbCellRoi in the manager
				selectImage(probWinId);
				roiManager("Select", nbCellRoi);
				run("Clear Outside", "stack");
				print("ROI zip: " + nbCellRoi + " traced ROI(s) - union applied to the probability map");
			} else {
				print("WARNING: the ROI zip is empty, no ROI to apply: " + roiZip);
			}
		} else {
			print("WARNING: no Manual ROI drawing ROI zip found for " + file + " - Clear Outside skipped");
		}

		// --- 32-bit to 8-bit + channel of the Probability maps ---
		run("8-bit");

		if (quantification == "Weka 3D_alpha") {
			// ============================================================
			// 3D ALPHA PATH: threshold the whole probability STACK,
			// label the 3D objects, measure them with the 3D ImageJ
			// Suite (volumes, N x N distance matrix, nearest
			// neighbours). ALPHA: some plugin keywords are
			// best-effort (3D Simple Segmentation, edge exclusion)
			// and the probability-stack layout is assumed to be
			// one z-block per class - to be checked at the first
			// real test. Every assumption is printed in the Log.
			// ============================================================
			print("ALPHA 3D: probability stack = " + nSlices + " slice(s), original Z = " + nzOriginal);
			// If the probability stack holds one z-block per class,
			// keep only the FIRST class block
			if (nSlices > nzOriginal && nSlices % nzOriginal == 0) {
				print("ALPHA 3D: assuming " + (nSlices / nzOriginal) + " class block(s), keeping the first one");
				run("Duplicate...", "title=[prob3d] duplicate range=1-" + nzOriginal);
				selectWindow("prob3d");
			} else {
				print("ALPHA 3D: probability stack used as is");
			}

			// --- Threshold of the whole stack ---
			if (thresholdChoice == "Auto") {
				setAutoThreshold(thresholdMethod + " dark");
				getThreshold(thrMin, thrMax);
				thrMethod = thresholdMethod;
				setOption("BlackBackground", true);
				run("Convert to Mask", "method=" + thresholdMethod + " background=Default calculate black");
			} else {
				setAutoThreshold(thresholdMethod + " dark"); // starting point for the sliders
				run("Threshold...");
				waitForUser("Adjust the threshold for this STACK (" + file + "), then click OK.");
				getThreshold(thrMin, thrMax);
				thrMethod = "Manual";
				close("Threshold");
				setThreshold(thrMin, thrMax);
				setOption("BlackBackground", true);
				run("Convert to Mask", "calculate");
			}
			print("Threshold used for " + file + " (3D): " + thrMethod + " [" + thrMin + " - " + thrMax + "]");

			// --- 3D labelling (ALPHA keywords, to be confirmed) ---
			run("3D Simple Segmentation", "lowthreshold=128 minsize=1 maxsize=-1");
			print("ALPHA 3D: 3D Simple Segmentation done");

			// Labelled stack (one value per object) = current window
			titleLabels3D = getTitle();
			saveAs("tiff", dirRes + base + "_Labels3D");

			// --- 3D Manager: measurements + distances ---
			optionsManager3D = "volume surface compactness fit_ellipse 3d_moments integrated_density std_dev_grey_value mode_grey_value minimum_grey_value maximum_grey_value feret distance_to_surface bounding_box sync distance_between_centers=10 distance_max_contact=1.80";
			if (exclude3D == "Yes") {
				optionsManager3D = optionsManager3D + " exclude_xy exclude_z"; // ALPHA keywords
			}
			run("3D Manager Options", optionsManager3D);
			run("3D Manager");
			Ext.Manager3D_AddImage();
			Ext.Manager3D_Count(nb3DObjects);
			print("3D objects detected in " + file + ": " + nb3DObjects);

			if (nb3DObjects == 0) {
				// ---------- No 3D object detected: Excel row = zero, continue ----------
				print("No 3D object detected in " + file + " - recorded as zero, batch continues");
				nbNoObject++;
				run("Clear Results");
				setResult("File", 0, file);
				setResult("Object", 0, "No object detected");
				setResult("Volume", 0, 0);
				setResult("NN Distance", 0, 0);
				setResult("NN Object", 0, "");
				updateResults();
				exportResultsTable(dirRes + "Results_3D_" + base + ".xlsx");
				g3File[nbRows3D] = file;
				g3Obj[nbRows3D] = "No object detected";
				g3Vol[nbRows3D] = 0;
				g3NNd[nbRows3D] = 0;
				g3NNo[nbRows3D] = "";
				nbRows3D++;
			} else {
				// Full measurements (volume, surface, compactness, ellipsoid,
				// bounding box, ...) saved by the Manager as a CSV
				Ext.Manager3D_Measure();
				Ext.Manager3D_SaveResult("M", dirRes + base + "_Measures3D.csv");
				Ext.Manager3D_CloseResult("M");

				// Distances between ALL objects -> N x N matrix saved as a CSV
				Ext.Manager3D_SelectAll();
				Ext.Manager3D_Distance();
				Ext.Manager3D_SaveResult("D", dirRes + base + "_Distances3D.csv");
				Ext.Manager3D_CloseResult("D");

				// Per-object volume + name (for the Excel)
				names3D = newArray(nb3DObjects);
				vols3D = newArray(nb3DObjects);
				for (o = 0; o < nb3DObjects; o++) {
					Ext.Manager3D_Measure3D(o, "Vol", volTmp);
					vols3D[o] = volTmp;
					Ext.Manager3D_GetName(o, nameTmp);
					names3D[o] = nameTmp;
					nbTotal3DObjects++;
				}

				// Nearest neighbour of each object, read back from the
				// distance matrix CSV (first column = object name,
				// following columns = distances, self = 0)
				nnDist3D = newArray(nb3DObjects);
				nnObj3D = newArray(nb3DObjects);
				for (o = 0; o < nb3DObjects; o++) {
					nnDist3D[o] = -1;
					nnObj3D[o] = "";
				}
				if (File.exists(dirRes + base + "_Distances3D.csv")) {
					distContents = File.openAsString(dirRes + base + "_Distances3D.csv");
					distLines = split(distContents, "\n");
					for (l = 1; l < lengthOf(distLines) && l <= nb3DObjects; l++) {
						colsDist = split(distLines[l], ",");
						if (lengthOf(colsDist) >= 2) {
							idxObj = l - 1;
							bestIdx = -1;
							bestVal = 0;
							for (c = 1; c < lengthOf(colsDist); c++) {
								valDist = parseFloat(colsDist[c]);
								if (c - 1 == idxObj) continue;
								if (isNaN(valDist)) continue;
								if (valDist > 0 && (bestIdx == -1 || valDist < bestVal)) {
									bestVal = valDist;
									bestIdx = c - 1;
								}
							}
							if (bestIdx >= 0) {
								nnDist3D[idxObj] = bestVal;
								nnObj3D[idxObj] = names3D[bestIdx];
							}
						}
					}
				} else {
					print("ALPHA 3D: distance matrix not found - nearest neighbours not computed");
				}

				// Per-image Excel (one row per 3D object)
				run("Clear Results");
				for (o = 0; o < nb3DObjects; o++) {
					setResult("File", o, file);
					setResult("Object", o, names3D[o]);
					setResult("Volume", o, vols3D[o]);
					setResult("NN Distance", o, nnDist3D[o]);
					setResult("NN Object", o, nnObj3D[o]);
				}
				updateResults();
				exportResultsTable(dirRes + "Results_3D_" + base + ".xlsx");

				// Global 3D rows
				for (o = 0; o < nb3DObjects; o++) {
					g3File[nbRows3D] = file;
					g3Obj[nbRows3D] = names3D[o];
					g3Vol[nbRows3D] = vols3D[o];
					g3NNd[nbRows3D] = nnDist3D[o];
					g3NNo[nbRows3D] = nnObj3D[o];
					nbRows3D++;
				}

				// Objects saved for later 3D viewing / OBJ export:
				// reopen with Plugins > 3D Manager > Load, then View
				Ext.Manager3D_Save(dirRes + base + "_Objects3D.zip");
				print("ALPHA 3D: for the OBJ export, load " + base + "_Objects3D.zip in the 3D Manager, View, then export from the 3D Viewer");
			}
			Ext.Manager3D_Close();
			run("Close All");
		} else {
		// v1.0.1: probability map slice to quantify (the active window is the
		// 8-bit probability map stack; the class order depends on the model)
		probSliceRun = probSlice;
		if (probSliceRun < 1) {
			print("WARNING: probability map slice below 1 - using slice 1");
			probSliceRun = 1;
		}
		if (probSliceRun > nSlices) {
			print("WARNING: probability map slice " + probSliceRun + " exceeds the number of probability slices (" + nSlices + ") - using slice 1");
			probSliceRun = 1;
		}
		print("Probability map slice quantified: " + probSliceRun + " / " + nSlices);
		setSlice(probSliceRun);

		// --- Threshold ---
		if (thresholdChoice == "Auto") {
			// Automatic threshold: method chosen at startup (Intermodes by default)
			setAutoThreshold(thresholdMethod + " dark");
			// Record the threshold values used (before Convert to Mask resets them)
			getThreshold(thrMin, thrMax);
			thrMethod = thresholdMethod;
			setOption("BlackBackground", true);
			run("Convert to Mask", "method=" + thresholdMethod + " background=Default calculate black");
		} else {
			// Manual threshold: adjusted by the user for EACH image
			setAutoThreshold(thresholdMethod + " dark"); // starting point for the sliders
			run("Threshold...");
			waitForUser("Adjust the threshold for this image (" + file + "), then click OK.");
			getThreshold(thrMin, thrMax);
			thrMethod = "Manual";
			close("Threshold");
			setThreshold(thrMin, thrMax);
			setOption("BlackBackground", true);
			run("Convert to Mask", "calculate");
		}
		print("Threshold used for " + file + ": " + thrMethod + " [" + thrMin + " - " + thrMax + "]");

		// v1.0.3: purge the traced cell/union ROIs before Analyze Particles
		// (the label image keeps the cell geometry for the attribution);
		// without this purge the traced cell ROIs were counted as objects
		clearRoiManager();

		// --- Analyze Particles (parameters applied, ROIs added to manager) ---
		if (particlesChoice == "Yes") {
			run("Analyze Particles...", "size=" + minSize + "-" + maxSize + " circularity=" + minCirc + "-" + maxCirc + " show=" + showOption + " display exclude clear add");
		} else {
			run("Analyze Particles...", "size=1-10.0 circularity=0.20-1.00 show=Masks display exclude clear add");
		}

		nRoi = roiManager("count");
		print("Objects detected in " + file + ": " + nRoi);

		// v1.0.3: attribute each detected object to its traced cell ROI
		// (index of the label value under the object; 0 = no traced ROI)
		cellOfObj = newArray(nRoi);
		for (r = 0; r < nRoi; r++) {
			cellOfObj[r] = 0;
		}
		if (roiApplied == 1 && nRoi > 0) {
			for (r = 0; r < nRoi; r++) {
				selectImage(lblId);
				roiManager("Select", r);
				getStatistics(lblArea, lblMean, lblMin, lblMax);
				cellOfObj[r] = round(lblMean);
			}
			print("Manual ROI attribution: " + nRoi + " object(s) attributed to their traced cell ROI");
			selectImage(lblId);
			close();
		}

		if (nRoi == 0) {
			// ---------- No object detected: log, Excel row = zero, continue ----------
			print("No object detected in " + file + " - recorded as zero, batch continues");
			nbNoObject++;
			saveAs("tiff", dirRes + base + "_NoObject"); // mask kept for traceability

			// Per-image Excel
			run("Clear Results");
			setResult("File", 0, file);
			setResult("Roi", 0, "No object detected");
			setResult("Manual ROI", 0, 0);
			setResult("Area", 0, 0);
			setResult("Mean", 0, 0);
			setResult("Min", 0, 0);
			setResult("Max", 0, 0);
			setResult("Thr Method", 0, thrMethod);
			setResult("Thr Min", 0, thrMin);
			setResult("Thr Max", 0, thrMax);
			setResult("Weka Pair", 0, pairChoose);
			setResult("Weka Model", 0, modelChosen);
			setResult("Weka Data", 0, dataChosen);
			setResult("Weka Version", 0, wekaVersion);
			updateResults();
			exportResultsTable(dirRes + "Results_ROI_" + base + ".xlsx");

			// Global summary row (counted as zero by the VBA macro)
			gFile[nbRows] = file;
			gRoi[nbRows] = "No object detected";
			gManualRoi[nbRows] = 0;
			gArea[nbRows] = 0;
			gMean[nbRows] = 0;
			gMin[nbRows] = 0;
			gMax[nbRows] = 0;
			gThrMethod[nbRows] = thrMethod;
			gThrMin[nbRows] = thrMin;
			gThrMax[nbRows] = thrMax;
			gWekaPair[nbRows] = pairChoose;
			gWekaModel[nbRows] = modelChosen;
			gWekaData[nbRows] = dataChosen;
			gWekaVersion[nbRows] = wekaVersion;
			nbRows++;

			// Cleanup before next image
			clearRoiManager();
			close("ROI Manager");
			run("Close All");
		} else {
			// ---------- Objects detected ----------
			roiManager("Save", dirRes + base + "_RoiSet.zip"); // ROI zip per image

			// Close everything, then re-import the original image for overlays + measures
			clearRoiManager();
			close("ROI Manager");
			wait(500);
			run("Close All");
			run("Bio-Formats Importer", "open=[" + dirRes + file + "] color mode=Default view=Hyperstack stack_order=XYCZT");
			imgTitle = getTitle();
			open(dirRes + base + "_RoiSet.zip"); // loads the detected ROIs into the ROI Manager
			roiManager("Show All");
			roiManager("Show None");
			roiManager("Show All");
			roiManager("Set Color", "yellow");
			roiManager("Show All with labels");
			saveAs("Tiff", dirRes + base + "_ResultRoiIn");   // original + ROIs + labels
			roiManager("Draw");
			saveAs("tiff", dirRes + base + "_CountSummary");  // ROIs drawn
			roiManager("Show All without labels");
			saveAs("Tiff", dirRes + base + "_ResultRoiOut");  // original + ROIs without labels

			// Measurements on the original image
			run("Clear Results");
			roiManager("Measure");

			// Read measured values, then rebuild the table with File/Roi columns
			fArea = newArray(nRoi);
			fMean = newArray(nRoi);
			fMin = newArray(nRoi);
			fMax = newArray(nRoi);
			for (r = 0; r < nRoi; r++) {
				fArea[r] = getResult("Area", r);
				fMean[r] = getResult("Mean", r);
				fMin[r] = getResult("Min", r);
				fMax[r] = getResult("Max", r);
				// Global summary row
				gFile[nbRows] = file;
				gRoi[nbRows] = "Roi" + (r + 1);
				gManualRoi[nbRows] = cellOfObj[r];
				gArea[nbRows] = fArea[r];
				gMean[nbRows] = fMean[r];
				gMin[nbRows] = fMin[r];
				gMax[nbRows] = fMax[r];
				gThrMethod[nbRows] = thrMethod;
				gThrMin[nbRows] = thrMin;
				gThrMax[nbRows] = thrMax;
				gWekaPair[nbRows] = pairChoose;
				gWekaModel[nbRows] = modelChosen;
				gWekaData[nbRows] = dataChosen;
				gWekaVersion[nbRows] = wekaVersion;
				nbRows++;
			}

			// Per-image Excel
			run("Clear Results");
			for (r = 0; r < nRoi; r++) {
				setResult("File", r, file);
				setResult("Roi", r, "Roi" + (r + 1));
				setResult("Manual ROI", r, cellOfObj[r]);
				setResult("Area", r, fArea[r]);
				setResult("Mean", r, fMean[r]);
				setResult("Min", r, fMin[r]);
				setResult("Max", r, fMax[r]);
				setResult("Thr Method", r, thrMethod);
				setResult("Thr Min", r, thrMin);
				setResult("Thr Max", r, thrMax);
				setResult("Weka Pair", r, pairChoose);
				setResult("Weka Model", r, modelChosen);
				setResult("Weka Data", r, dataChosen);
				setResult("Weka Version", r, wekaVersion);
			}
			updateResults();
			exportResultsTable(dirRes + "Results_ROI_" + base + ".xlsx");

			// Cleanup before next image
			clearRoiManager();
			close("ROI Manager");
			run("Close All");
		}
		} // end of 2D analysis (else of the 3D alpha path)
		} // end of "Trainable Weka Segmentation window found"
	} else {
		print("File ignored: " + file);
	}
}

// Global summary table (whole batch, including "No object detected" rows)
if (quantification == "Weka segmentation") {
run("Clear Results");
for (r = 0; r < nbRows; r++) {
	setResult("File", r, gFile[r]);
	setResult("Roi", r, gRoi[r]);
	setResult("Manual ROI", r, gManualRoi[r]);
	setResult("Area", r, gArea[r]);
	setResult("Mean", r, gMean[r]);
	setResult("Min", r, gMin[r]);
	setResult("Max", r, gMax[r]);
	setResult("Thr Method", r, gThrMethod[r]);
	setResult("Thr Min", r, gThrMin[r]);
	setResult("Thr Max", r, gThrMax[r]);
	setResult("Weka Pair", r, gWekaPair[r]);
	setResult("Weka Model", r, gWekaModel[r]);
	setResult("Weka Data", r, gWekaData[r]);
	setResult("Weka Version", r, gWekaVersion[r]);
}
updateResults();
exportResultsTable(dirRes + "GlobalTable.xlsx");
} else {
// 3D alpha: global summary table (one row per 3D object)
run("Clear Results");
for (r = 0; r < nbRows3D; r++) {
	setResult("File", r, g3File[r]);
	setResult("Object", r, g3Obj[r]);
	setResult("Volume", r, g3Vol[r]);
	setResult("NN Distance", r, g3NNd[r]);
	setResult("NN Object", r, g3NNo[r]);
}
updateResults();
exportResultsTable(dirRes + "GlobalTable3D.xlsx");
}

} else if (quantification == "Size measurement (manual)") {
    // ========================================================
    // QUANTIFICATION = SIZE MEASUREMENT (manual)
    // Size measurement integration: draw lines with the
    // Segmented Line tool on the whitelisted images of the OUTPUT
    // folder, calibrated length per line, one Excel per image +
    // batch recap. The images are read directly in the OUTPUT
    // folder, like the Weka quantification. The method is saved
    // in the workflow settings (key "measure_method").
    // CODING RULE: functions only READ globals and return ONE
    // value, every global write happens here at top level.
    // ========================================================
    print("Size measurement (manual): the whitelisted images of the OUTPUT folder will be measured.");

    measMaxLines = 200;
    mesMaxTotal = 5000;
    measMethods = newArray("Manual - draw with the Segmented Line tool", "Automatic (segmentation) - to come");

    // Method: saved settings if valid, else dialog
    measMethod = "";
    if (settingsLoaded == 1) {
        measMethod = readSetting("measure_method");
        if (!valueInList(measMethod, measMethods)) measMethod = "";
    }
    if (measMethod == "") {
        measMethod = methodDialogMeas();
    } else {
        print("[Measurement] Method (saved): " + measMethod);
    }
    if (startsWith(measMethod, "Automatic")) {
        Dialog.create("Automatic method - to come");
        Dialog.addMessage("The AUTOMATIC method (segmentation) is not implemented yet.\nIt will be added in a future version.\n\nContinue anyway with the MANUAL method?");
        Dialog.addCheckbox("Continue with the Manual method", true);
        Dialog.show();
        if (!Dialog.getCheckbox()) exit("Macro stopped. Relaunch it when the automatic method is available.");
        print("[Measurement] Automatic method not available: continuing in MANUAL mode.");
    }

    // No purge prompt anymore: the Measurements_*/Mesures_* files of the
    // previous runs are automatically ARCHIVED by the common init

    clearRoiManager();
    run("Clear Results");

    // File list + preview before processing
    measFileList = getFileList(dirOutput);
    Array.sort(measFileList);
    measNbFiles = 0;
    for (f = 0; f < lengthOf(measFileList); f++)
        if (!isNonImage(measFileList[f])) measNbFiles = measNbFiles + 1;
    if (measNbFiles == 0) exit("No image found in: " + dirOutput);

    measPreview = "Image files to process (" + measNbFiles + "):";
    measPreviewNb = 0;
    for (f = 0; f < lengthOf(measFileList); f++) {
        if (!isNonImage(measFileList[f]) && measPreviewNb < 15) {
            measPreview = measPreview + "\n  " + measFileList[f];
            measPreviewNb = measPreviewNb + 1;
        }
    }
    if (measNbFiles > 15) measPreview = measPreview + "\n  ...";
    Dialog.create("Start processing");
    Dialog.addMessage(measPreview + "\n\nMethod: " + measMethod);
    Dialog.addCheckbox("Start processing", true);
    Dialog.show();
    if (!Dialog.getCheckbox()) exit("Macro stopped by the user.");
    print("[Measurement] " + measNbFiles + " image file(s) to process in " + dirOutput);

    // Batch state (all global writes at top level)
    measChannelNames = newArray("C1");
    measChannelOfInterest = 0;
    measChannelsConfigured = false;
    measRecapFile = newArray(mesMaxTotal);
    mesRecapRoi = newArray(mesMaxTotal);
    measRecapLength = newArray(mesMaxTotal);
    measRecapUnit = newArray(mesMaxTotal);
    measNbMeasures = 0;
    mesNbSeries = 0;
    measNbMeasured = 0;
    measNbSkipped = 0;

    run("Bio-Formats Macro Extensions");

    // Main loop: files -> series -> drawing -> measures
    for (f = 0; f < lengthOf(measFileList); f++) {
        measFileName = measFileList[f];
        if (isNonImage(measFileName)) {
            print("[Measurement] File ignored: " + measFileName);
        } else {
            measPath = dirOutput + measFileName;
            measBase = baseNameMeas(measFileName);
            Ext.setId(measPath);
            // Output variable pattern (official Bio-Formats macros):
            // Ext.getSeriesCount fills the variable passed as argument
            Ext.getSeriesCount(measFileSeriesCount);
            // Importer option "series_N" is ONE-BASED (series_1 =
            // first series), unlike Ext.setSeries (zero-based)
            for (s = 0; s < measFileSeriesCount; s++) {
                measImageName = measBase;
                if (measFileSeriesCount > 1) measImageName = measBase + "_series" + (s + 1);
                measOptions = "open=[" + measPath + "] color_mode=Grayscale view=Hyperstack stack_order=XYCZT";
                if (measFileSeriesCount > 1) measOptions = measOptions + " series_" + (s + 1);
                run("Bio-Formats Importer", measOptions);
                measImageId = getImageID();
                mesNbSeries = mesNbSeries + 1;
                print("[Measurement] Processing: " + measImageName);
                getDimensions(widthMeas, heightMeas, measNbChannels, measNbSlices, measNbFrames);

                // Channel configuration on the first image of the batch
                // (INLINE dialog: assignments made inside functions are
                //  not reliable in the ImageJ macro language)
                if (!measChannelsConfigured) {
                    if (measNbChannels > 1) {
                        measChannelNames = detectChannelNamesMeas(getMetadata("Info"), measNbChannels);
                        Dialog.create("Batch channels - detected on the first image");
                        Dialog.addMessage("Detected channel names (editable), applied to the whole batch.\nCheck the order for the LIF format.");
                        for (c = 0; c < measNbChannels; c++)
                            Dialog.addString("Channel " + (c + 1), measChannelNames[c]);
                        Dialog.addChoice("Channel of interest (shown for drawing)", measChannelNames, measChannelNames[0]);
                        Dialog.show();
                        for (c = 0; c < measNbChannels; c++)
                            measChannelNames[c] = replace(Dialog.getString(), "/", "-");
                        measChoice = replace(Dialog.getChoice(), "/", "-");
                        measChannelOfInterest = 0;
                        for (c = 0; c < measNbChannels; c++)
                            if (measChannelNames[c] == measChoice) measChannelOfInterest = c;
                    } else {
                        measChannelNames = newArray("C1");
                        measChannelOfInterest = 0;
                    }
                    measChannelsConfigured = true;
                    print("[Measurement] Channel of interest: " + measChannelNames[measChannelOfInterest]);
                }

                // Show the channel of interest, Z slice BEFORE the channel.
                // The full hyperstack stays available: free navigation.
                selectImage(measImageId);
                if (measNbSlices > 1) Stack.setSlice(1);
                if (measNbChannels > 1) Stack.setChannel(minOf(measChannelOfInterest + 1, measNbChannels));

                clearRoiManager();
                setTool("polyline");   // Segmented Line tool

                // Manual mode: interactive drawing session.
                // (Automatic mode planned: object segmentation to replace
                //  this session and fill the ROI Manager directly.)
                measNbLines = tracingSessionMeas(measImageName);

                if (measNbLines == 0) {
                    print("[Measurement] " + measImageName + ": no line drawn, image skipped.");
                    measNbSkipped = measNbSkipped + 1;
                    selectImage(measImageId);
                    close();
                } else {
                    measLengths = measureAndExportMeas(measImageName, measImageId);
                    selectImage(measImageId);
                    getPixelSize(measUnit, pwMesTop, phMesTop);
                    close();
                    // Batch recap filled at top level (global writes from
                    // a function are not reliable)
                    for (t = 0; t < measNbLines; t++) {
                        if (measNbMeasures < mesMaxTotal) {
                            measRecapFile[measNbMeasures] = measImageName;
                            mesRecapRoi[measNbMeasures] = "Line" + (t + 1);
                            measRecapLength[measNbMeasures] = measLengths[t];
                            measRecapUnit[measNbMeasures] = measUnit;
                            measNbMeasures = measNbMeasures + 1;
                        } else {
                            print("[Measurement] WARNING: limit of " + mesMaxTotal + " measurements reached, batch recap truncated.");
                        }
                    }
                    measNbMeasured = measNbMeasured + 1;
                }
            }
        }
    }

    // Batch recap + end (settings saved by the common workflow dialog)
    if (measNbMeasures > 0) exportRecapMes();
    print("[Measurement] End: " + measNbMeasured + " image(s) measured, " + measNbMeasures + " line(s) in total.");
    print("[Measurement] Results in: " + dirOutput);

} else {
    // ========================================================
    // QUANTIFICATION = None: nothing to quantify
    // ========================================================
    print("Quantification: none - no quantification step.");
    nbProcessed = 0;
    nbNoObject = 0;
    nbRows = 0;
}

// ============================================================
// END OF WORKFLOW
// ============================================================
run("Close All");

// ============================================================
// SAVE SETTINGS: propose to save the choices of this session
// (reloaded at the next start, see the top of the macro)
// ============================================================
Dialog.create("Save settings");
Dialog.addMessage("Save the choices of this session for the next ones?\nThey will be proposed at the next start.\n\nWARNING: if the settings file already exists, it will be REPLACED\n(the previous version is automatically backed up as *_backup.txt,\nbut save a copy yourself if you want to keep several profiles).\n\nTo CHANGE the settings file location: edit the field below\n(the change is remembered automatically, no code editing needed).");
Dialog.addRadioButtonGroup("Save settings?", newArray("Yes", "No"), 1, 2, "Yes");
Dialog.addString("Settings file: ", settingsFile, 70);
Dialog.show();
if (Dialog.getRadioButton() == "Yes") {
	newSettingsPath = trim(Dialog.getString());
	if (newSettingsPath != "" && newSettingsPath != settingsFile) {
		if (!isSettingsFileUsable(newSettingsPath)) {
			print("WARNING: the settings location must be a FILE (folder + file name), not a folder: " + newSettingsPath + " - keeping: " + settingsFile);
			showMessage("Settings location refused", "The settings location must be a FILE (folder + file name), not a folder:\n" + newSettingsPath + "\n\nKeeping the current location:\n" + settingsFile);
		} else {
			settingsFile = newSettingsPath;
			if (settingsLocation == "") {
				// remember the new location in the pointer file
				File.delete(pointerFile);
				if (settingsFile != settingsHomeDir + "ScopeQuant_settings.txt") {
					File.append(settingsFile + "\n", pointerFile);
					print("Settings location changed - pointer updated: " + pointerFile);
				} else {
					print("Back to the default settings location (pointer removed).");
				}
			} else {
				print("WARNING: the location is forced by the macro code (settingsLocation) - pointer not updated.");
			}
		}
	}
	if (File.exists(settingsFile)) {
		// automatic backup of the previous version before replacing it
		if (endsWith(settingsFile, ".txt")) {
			settingsBackupPath = substring(settingsFile, 0, lengthOf(settingsFile) - 4) + "_backup.txt";
		} else {
			settingsBackupPath = settingsFile + "_backup.txt";
		}
		File.copy(settingsFile, settingsBackupPath);
		print("Previous settings backed up in: " + settingsBackupPath);
		File.delete(settingsFile);
	}
	File.append("preprocessing=" + preProcessing + "\n", settingsFile);
	File.append("quantification=" + quantification + "\n", settingsFile);
	File.append("input_folder=" + dirInput + "\n", settingsFile);
	File.append("working_folder=" + dirOutput + "\n", settingsFile);
	if (quantification == "Weka segmentation" || quantification == "Weka 3D_alpha") {
		File.append("weka_folder=" + dirWekaRoot + "\n", settingsFile);
		File.append("weka_pair=" + pairChoose + "\n", settingsFile);
		File.append("weka_slice=" + probSlice + "\n", settingsFile);
		File.append("threshold_type=" + thresholdChoice + "\n", settingsFile);
		File.append("threshold_method=" + thresholdMethod + "\n", settingsFile);
		File.append("exclude_edges_3d=" + exclude3D + "\n", settingsFile);
		File.append("particles_choice=" + particlesChoice + "\n", settingsFile);
		File.append("min_size=" + minSize + "\n", settingsFile);
		File.append("max_size=" + maxSize + "\n", settingsFile);
		File.append("min_circ=" + minCirc + "\n", settingsFile);
		File.append("max_circ=" + maxCirc + "\n", settingsFile);
		File.append("show=" + showOption + "\n", settingsFile);
	}
	if (quantification == "Size measurement (manual)") {
		File.append("measure_method=" + measMethod + "\n", settingsFile);
	}
	print("Settings saved in: " + settingsFile);
}

elapsedTime = (getTime() - startTime) / 1000;
minutes = floor(elapsedTime / 60);
seconds = floor(elapsedTime % 60);
message = "WORKFLOW DONE\nPre-processing: " + preProcessing + "\nQuantification: " + quantification;
if (quantification == "Weka segmentation") {
	message = message + "\nImages quantified: " + nbProcessed + "\nImages without object: " + nbNoObject + "\nExcel rows: " + nbRows;
}
if (quantification == "Weka 3D_alpha") {
	message = message + "\nImages quantified (3D): " + nbProcessed + "\nImages without object: " + nbNoObject + "\n3D objects total: " + nbTotal3DObjects + "\nExcel rows: " + nbRows3D;
}
if (quantification == "Size measurement (manual)") {
	message = message + "\nImages measured: " + measNbMeasured + "\nImages without line (skipped): " + measNbSkipped + "\nLines measured: " + measNbMeasures;
}
waitForUser(message + "\nDuration: " + minutes + " min " + seconds + " s");