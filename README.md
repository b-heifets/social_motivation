# social_motivation
This repository contains the custom script to obtain Behavioral Economics (BE parameters and curves) used in the manuscript: The Price of Company: Behavioral-Economic Measures for Social Reinforcement Flexibility in Mice .

 Demand Curve Analysis: Behavioral Economic (BE) Methods

**A beginner-friendly guide to running `all_BE_methods.ipynb` on your own computer.**

You do **not** need any programming experience. If you can install a program, open an Excel file and click a few buttons, you can use this tool.

---

## What does this tool do?

You give it an **Excel file** with how much each subject consumed (e.g., responses, rewards, drug doses) at each price/cost. The tool then:

1. Fits **six different demand-curve methods** to every subject.
2. Estimates key behavioral-economic values such as **Q0**, **α (a)**, **k**, **R²**, **Pmax** and **Omax**.
3. Saves **one Excel results file** and a set of **graphs (PNG images)** in your folder.

---

## Table of contents

**Part 1: How to use it (start here)**
1. [Before you begin: what you need](#1-before-you-begin-what-you-need)
2. [Install Anaconda (one time only)](#2-install-anaconda-one-time-only)
3. [Set up your project folder](#3-set-up-your-project-folder)
4. [Prepare your Excel data file](#4-prepare-your-excel-data-file)
5. [Open the script](#5-open-the-script)
6. [Tell the script which file to analyze](#6-tell-the-script-which-file-to-analyze)
7. [Run the analysis](#7-run-the-analysis)
8. [Find and understand your results](#8-find-and-understand-your-results)
9. [Running it again with new data](#9-running-it-again-with-new-data)
10. [Troubleshooting](#10-troubleshooting)

**Part 2: How the script works (optional reading)**
- [A. Overview of the steps](#a-overview-of-the-steps)
- [B. The six curve-fitting methods](#b-the-six-curve-fitting-methods)
- [C. The Pmax / Omax calculations](#c-the-pmax--omax-calculations)
- [D. Settings you can change](#d-settings-you-can-change)
- [E. Good to know](#e-good-to-know)
- [F. References](#f-references)

---

# PART 1: HOW TO USE IT

## 1. Before you begin: what you need

| You need | Notes |
|---|---|
| A computer (Windows or Mac) | About 5 GB of free disk space for Anaconda |
| An internet connection | Only for downloading Anaconda. The analysis itself runs offline |
| The script file `all_BE_methods.ipynb` | Save it from wherever it was shared with you (email, cloud drive, repository). Use the **Download** button rather than "Save page as…" |
| Your data in an Excel file (`.xlsx`) | See [Step 4](#4-prepare-your-excel-data-file) for the exact layout |

---

## 2. Install Anaconda (one time only)

**Anaconda** is a free program that installs Python and everything this script needs (NumPy, pandas, SciPy, Matplotlib, openpyxl) in one go. It also includes **Jupyter**, the tool that opens and runs the script.

### Windows

1. Go to **https://www.anaconda.com/download**
2. Download the **Windows** installer (a file ending in `.exe`). The site may ask for an email address; you can usually skip it using the "Skip registration" link.
3. Double-click the downloaded file to start the installer.
4. Click **Next** → **I Agree**.
5. When asked *"Install for"*, choose **Just Me (recommended)**.
6. Keep the default install location and the default checkboxes. Click **Install** and wait (this can take several minutes).
7. Click **Next**, then **Finish**.

### Mac

1. Go to **https://www.anaconda.com/download**
2. Download the **macOS** installer. Pick the one matching your Mac: **Apple Silicon** (M1, M2, M3, M4 chips) or **Intel**. If you are unsure, click the Apple menu  → **About This Mac** and check the "Chip" or "Processor" line.
3. Double-click the downloaded `.pkg` file.
4. Click **Continue** through the screens and **Agree** to the license.
5. Keep the default install settings and click **Install** (enter your Mac password if asked).
6. Click **Close** when it's done.

### Check that it worked

- **Windows:** open the **Start menu** and type `Anaconda Navigator`.
- **Mac:** open **Launchpad** and look for **Anaconda-Navigator**.

If you can see it, you're done with the installation. You never need to do this step again.

---

## 3. Set up your project folder

Keeping everything for one analysis in **one folder** makes life much easier, because the script reads and saves files in the same place where it lives.

1. Create a new folder somewhere easy to find, for example:
   - Windows: `Documents\DemandAnalysis`
   - Mac: `Documents/DemandAnalysis`
2. Copy **two files** into that folder:
   - `all_BE_methods.ipynb` (the script)
   - Your Excel data file (e.g., `my_data.xlsx`)

Your folder should look like this:

```
DemandAnalysis/
├── all_BE_methods.ipynb     ← the script
└── my_data.xlsx             ← your data
```

> **Tip:** Avoid putting the folder on a network drive or in a location that syncs constantly (like some cloud-drive folders) while the script runs. A plain local folder such as Documents is the safest.

---

## 4. Prepare your Excel data file

The script reads the **first sheet** of an `.xlsx` file and expects this layout:

| Cost | Subject_1 | Subject_2 | Subject_3 |
|-----:|----------:|----------:|----------:|
| 1    | 50        | 62        | 41        |
| 2    | 44        | 55        | 38        |
| 4    | 30        | 41        | 20        |
| 8    | 15        | 22        | 9         |
| 16   | 6         | 9         | 0         |
| 32   | 1         | 2         | 0         |

**Rules:**

- **Row 1** holds the column titles.
- **Column A (the first column)** holds the **cost / price** values (numbers only, e.g., fixed-ratio requirements). The title of this column can be anything.
- **Every other column is one subject.** The column title is the subject's name or ID (e.g., `Rat01`, `P12`, `S3`).
- The cells below hold the **consumption** for that subject at that cost (numbers only).
- Use a **separate column for each subject** and the **same cost values for everyone**.
- **Zeros are allowed.** (Five of the six methods ignore zeros when fitting; the ZBEn method keeps them. See [Part 2](#b-the-six-curve-fitting-methods).)
- Each subject needs **at least 3 usable data points** to be fitted. Subjects with fewer are kept in the results, but their cells are left empty.
- Save the file as **Excel Workbook (.xlsx)**, not `.xls` or `.csv`.

**Please avoid:**

- These characters in subject names: `/ \ : * ? " < > |`. The script uses subject names to name the picture files, and these characters can cause errors.
- Merged cells, extra header rows, notes or totals in the sheet.
- Text such as "N/A" or "-" in data cells. Leave unusable cells empty instead, or enter 0 if that is what you mean.
- Cost values larger than **100**. The fitted curves are drawn from cost 0.01 to 100 (see [Part 2, section E](#e-good-to-know)).

---

## 5. Open the script

1. Open **Anaconda Navigator** (Start menu on Windows, Launchpad on Mac). It can take a minute to start the first time.
2. Click **Launch** under **JupyterLab** (or **Notebook** if you see that instead; both work). Your web browser will open a new page. This is normal and **does not need internet**. It is Jupyter running on your own computer.
3. On the left side you will see a file list. **Double-click through the folders** until you reach your project folder (e.g., `Documents` → `DemandAnalysis`).
4. **Double-click `all_BE_methods.ipynb`** to open it.

You will see the script split into gray boxes called **cells**. There are only two:

- **Cell 1 (the big one):** contains all the calculations. You never need to edit it.
- **Cell 2 (the small one at the bottom):** where you type your file names.

> **Alternative way to open Jupyter:** open **Anaconda Prompt** (Windows) or **Terminal** (Mac), type `jupyter lab` and press Enter.

---

## 6. Tell the script which file to analyze

Scroll to the **last cell** at the bottom. It looks like this:

```python
# Path to Excel input file
input_file = "my_consumption_example.xlsx"
output_file = "demand_results_example.xlsx"

# Run the analysis
results, all_results = analyze_demand_curve(input_file, output_file, make_plots=True)
```

Change only the text **between the quotation marks**:

- `input_file` → the exact name of **your** Excel data file, including `.xlsx`
- `output_file` → the name you want for the **results** file (it will be created for you)

For example:

```python
input_file = "my_data.xlsx"
output_file = "my_data_results.xlsx"
```

Things to keep in mind:

- Keep the **quotation marks** and the **`.xlsx`** ending.
- Spelling, capital letters and spaces must match the real file name exactly.
- The data file must be in the **same folder** as the script.

---

## 7. Run the analysis

You must run **Cell 1 first** (it teaches the computer how to do the analysis) and **then Cell 2** (it starts the analysis).

### The easiest way: run everything at once

- **JupyterLab:** top menu **Run → Run All Cells**
- **Classic Notebook:** top menu **Cell → Run All**

### Or, one cell at a time

1. Click inside the first (big) cell.
2. Press **Shift + Enter** on your keyboard. Nothing visible happens. That's fine.
3. The cursor moves to the last cell. Press **Shift + Enter** again.

### While it runs

- A `[*]` appears next to the cell. It turns into a **number** (like `[2]`) when finished.
- Graphs will appear on the page one after another.
- **It can take from under a minute to several minutes**, depending on how many subjects you have. Some of the fitting methods perform a thorough search for the best curve, which takes time. Please be patient and don't close the browser tab.
- You may see yellow or pink text with the word **Warning**. These are usually harmless messages from the math routines. A **red error box** is a real problem; see [Troubleshooting](#10-troubleshooting).

### When it's done

The `[*]` has become a number, and your results are in your project folder.

---

## 8. Find and understand your results

Everything is saved **in the same folder as the script**. After a successful run, your folder will look like this:

```
DemandAnalysis/
├── all_BE_methods.ipynb
├── my_data.xlsx                      ← your original data (never modified)
│
├── my_data_results.xlsx              ← MAIN RESULTS FILE
│
├── Subject_1.png                     ← one graph per subject
├── Subject_2.png
├── Subject_3.png
│
├── Group-level average.png           ← average curves for all subjects
│
├── fixed_k_vs_R2.png                 ← "k vs R²" diagnostic graphs
├── global_k_vs_R2.png
├── robust_k_vs_R2.png
├── global_ls_k_vs_R2.png
│
├── Improved_R2_distribution.png      ← histograms of model fit quality
└── ZBEn_R2_distribution.png
```

### 8.1 The results Excel file

Open it in Excel. It contains these sheets:

| Sheet | What's inside |
|---|---|
| **Parameters** | **The main table.** One row per subject, with the fitted values for every method (explained below) |
| **fixed_curves** | The smooth fitted curve for each subject, using the *fixed* method |
| **global_curves** | Same, for the *global* method |
| **robust_curves** | Same, for the *robust* method |
| **improved_curves** | Same, for the *improved* method |
| **global_ls_curves** | Same, for the *global_ls* method |
| **zben_curves** | Same, for the *ZBEn* method |

(A `*_curves` sheet is only created if at least one subject was fitted successfully with that method.)

**Reading the Parameters sheet.** Column names follow the pattern `method_value`. For example, `robust_Q0` is the Q0 value from the *robust* method.

| Value | What it means |
|---|---|
| `Q0` | Fitted consumption when the cost is (almost) zero, i.e., the *demand intensity* |
| `a` | Rate of decline in consumption as cost increases (often called α, *essential value* is derived from it). Larger = demand falls faster. For ZBEn this is the normalized α |
| `k` | Range of the curve (how far consumption can fall) in the Hursh & Silberberg model. Empty for ZBEn and the improved model |
| `P0`, `b` | Extra parameters that only exist in the *improved* model |
| `R2` | **How well the curve fits** the data (closer to 1 = better). Note that R² is measured on a different scale for some methods (see Part 2) |
| `Pmax_…` | **Pmax**: the price at which demand switches from inelastic to elastic (peak responding) |
| `Omax_…` | **Omax**: the maximum output/expenditure estimate. See the note in [section E](#e-good-to-know) |

Pmax has several variants (`_elast`, `_hursh`, `_deriv`, `_obs`, `_lambert`, `_improved`, `_model`) because there are multiple ways to compute it. They are explained in [Part 2, section C](#c-the-pmax--omax-calculations).

**Curve sheets.** For each subject there are three columns: `Subject_C` (cost), `Subject_Q` (predicted consumption), and `Subject_Expenditure (C*Q)`. These are handy if you want to make your own graphs in Excel or another program.

> **Empty cells in Parameters** mean the method could not be fitted for that subject (e.g., fewer than 3 usable points, or the fit did not converge). That is expected for some noisy subjects.

### 8.2 The graphs

| File | What you see |
|---|---|
| `<Subject>.png` | **Left:** demand curves (consumption vs. cost, both on log axes). **Right:** expenditure (cost × consumption) vs. cost. Red dots are the observed data; each colored line is a different method |
| `Group-level average.png` | The same two plots, but averaged across all subjects for each method |
| `<method>_k_vs_R2.png` | For the four Hursh-family methods: each dot is a subject, showing its k against its R². The dashed red line is the mean k |
| `Improved_R2_distribution.png` | Histogram of R² values for the *improved* method |
| `ZBEn_R2_distribution.png` | Histogram of R² values for the *ZBEn* method |

**Line colors:** fixed = black, global = blue, robust = green, improved = orange, global_ls = purple, zben = brown.

---

## 9. Running it again with new data

- **Same folder, new data:** change `input_file` and `output_file` in the last cell, then run the cells again. ⚠️ **All PNG files with the same names are overwritten**, and so is the results file if you reuse its name.
- **Recommended:** make a **new project folder for every dataset** (copy the script into it). That way results from different studies never get mixed up or overwritten.
- If you've closed Jupyter: open Anaconda Navigator → Launch JupyterLab → open the notebook again → **run Cell 1 before Cell 2** (or use *Run All Cells*).

**To close everything:** save (Ctrl+S / Cmd+S), close the browser tab, then go back to the Anaconda/Jupyter window (or Prompt/Terminal) and shut it down (press **Ctrl+C** twice in a Prompt/Terminal window, or close it).

---

## 10. Troubleshooting

| What you see | What it means / how to fix it |
|---|---|
| `FileNotFoundError: ... my_data.xlsx` | The script can't find your data file. Check that (1) the file is in the **same folder** as the script, (2) the name in the last cell matches **exactly** (including `.xlsx` and capital letters), and (3) you opened the notebook from inside that folder |
| `PermissionError: ... results.xlsx` | The results file is **open in Excel**. Close it and run again |
| `NameError: name 'analyze_demand_curve' is not defined` (or similar `NameError`) | You ran the last cell **before** the first one. Run **Cell 1** first, then **Cell 2** (or use *Run All Cells*) |
| `ModuleNotFoundError: No module named 'openpyxl'` (or another package) | A required package is missing. Open **Anaconda Prompt** (Windows) or **Terminal** (Mac) and type `conda install openpyxl` (swap in the package name from the error), press Enter, then restart Jupyter |
| `ValueError` / `KeyError` mentioning columns or data | Check your Excel layout ([Step 4](#4-prepare-your-excel-data-file)): cost in column A, numbers only, no extra header rows or text in data cells |
| The `[*]` stays for a long time | It's probably still working. Large datasets can take many minutes. To stop it, use the **■ Stop** (interrupt) button in the toolbar |
| Many empty cells in the Parameters sheet for one subject | That subject has too few usable data points or a very irregular pattern, so the curve could not be fitted. This is normal |
| The page seems frozen or behaves strangely | Menu **Kernel → Restart Kernel** (then run the cells again from the top) |
| Graphs aren't appearing in the folder | Check for a red error message above. The graphs are saved while the script runs, and a crash stops saving |

Still stuck? Copy the **last line of the red error message** and send it to the person who shared this tool with you. It almost always shows exactly what went wrong.

---
---

# PART 2: HOW THE SCRIPT WORKS (OPTIONAL)

*You don't need to read this part to use the tool. It's here for anyone who wants to know what happens "under the hood" or who needs to describe the methods in a report.*

## A. Overview of the steps

When you run `analyze_demand_curve(input_file, output_file)`, the script does the following in order:

1. **Reads the Excel file.** Column 1 becomes the cost values, and every other column becomes one subject.
2. **Estimates two "global k" values** (used by two of the methods):
   - **Median k:** fits the robust method to every subject, then takes the median of all their k values (limited to the range 1e-7 to 2).
   - **Least-squares k:** finds the single k that gives the smallest total error across *all* subjects together.
3. **Fits every subject with every method** (six in total; see section B). Subjects with fewer than 3 usable points, or whose fit fails, get empty cells instead of stopping the whole run.
4. **Builds smooth curves** for each fit across a grid of 1,000 cost values between 0.01 and 100, and computes Pmax and Omax.
5. **Draws and saves the graphs** (per-subject, group average, k-vs-R² and R² histograms).
6. **Writes the results** to the output Excel file (a *Parameters* sheet plus one curves sheet per method).

## B. The six curve-fitting methods

Five methods come from two published demand models; the sixth (ZBEn) comes from a third.

### Hursh & Silberberg (2008) exponential demand: four variants

All four fit the same equation, in log10 units:

```
log10(Q) = log10(Q0) + k × ( e^(−a × Q0 × cost) − 1 )
```

They differ only in **how k is chosen**:

| Method name | How k is determined |
|---|---|
| `fixed` | k is set to **1.8** for everyone |
| `global` | k is the **median** of the individual (robust) k values from all subjects |
| `robust` | k is **estimated separately for each subject** (starting guess 1.18, upper limit 2) |
| `global_ls` | One k for all subjects, chosen to **minimize the total squared error across the whole dataset** |

For these four methods, **zero-consumption points are removed** before fitting (a logarithm of zero is undefined). R² is calculated on the log10 scale. The fits use bounded non-linear least squares (`scipy.optimize.curve_fit`).

### `improved`: Newman & Ferrario (2020)

```
Q = Q0 × ( 1 + (cost / P0)^b ) ^ ( −a / b )
```

- Four parameters: **Q0, P0, a, b**.
- Fitted on the **natural (non-log) scale** using a global search algorithm (`differential_evolution`, with a fixed random seed so results are reproducible).
- Zeros are removed, like the Hursh methods.
- Pmax and Omax are calculated directly from the parameters, and only exist when a > 1.

### `zben`: Gilroy et al. (2021) Zero-Bounded Exponential, normalized

- A model designed to **keep zero-consumption data points** instead of throwing them away.
- Data are transformed with a **log-like inverse hyperbolic sine (IHS)** function, which is defined at zero. The curve is fitted on this transformed scale with two parameters: **α (normalized)** and **Q0**.
- Fitted with `differential_evolution` and a fixed random seed.
- R² is calculated on the natural scale. There is no k parameter, so the `k` column is empty.
- Pmax and Omax are found by locating the **peak of cost × consumption** (expenditure) on the fitted curve.

## C. The Pmax / Omax calculations

**Pmax** is the price at which responding is at its peak (where demand goes from inelastic to elastic). **Omax** is the output at that point. For the four Hursh-family methods the script calculates Pmax in five different ways so they can be compared:

| Column suffix | Method |
|---|---|
| `_elast` | The price where **elasticity ≈ −1** on the fitted curve |
| `_hursh` | The **closed-form approximation** from the Hursh framework: `Pmax ≈ k × ln(10) / (a × Q0)` |
| `_deriv` | The price where the **slope of expenditure ≈ 0** (numerical derivative) |
| `_obs` | The price where the **fitted expenditure is highest** on the 1,000-point grid |
| `_lambert` | The **exact analytic solution** using the Lambert W function |

Other models:

- `_improved` (improved model): exact formula `Pmax = P0 / (a − 1)^(1/b)`
- `_model` (ZBEn): peak of expenditure on the fitted curve grid

## D. Settings you can change

You can change the following by editing the code (ideally only if you understand the effect):

| Setting | Where | Default |
|---|---|---|
| Turn off the **per-subject** pictures | Last cell: `make_plots=False` | `True` |
| Fixed k for the `fixed` method | `k = 1.8` inside `fit_subject` | 1.8 |
| Cost range of the fitted curves | `np.linspace(0.01, 100, 1000)` (appears in several places) | 0.01 to 100 |
| Random seed (for reproducible results) | `RANDOM_SEED = 42` | 42 |
| Upper limit for k | Several `2` bounds in the Hursh fitting code | 2 |

> Setting `make_plots=False` skips only the individual subject graphs. The group-level graph, the diagnostic graphs and the Excel file are still produced.

## E. Good to know

- **Curve range:** fitted curves, Pmax and Omax are computed on a cost grid from **0.01 to 100**. If your cost values go beyond 100, or your real Pmax is above 100, change the grid (see section D) so it covers your data.
- **Minimum data:** at least **3** usable data points per subject (positive values for the Hursh/improved methods; non-negative for ZBEn).
- **Reproducibility:** the random search methods use a fixed seed (42), so you get the same results each time you run the same data.
- **`k vs R²` plots:** for `fixed`, `global` and `global_ls`, k is the same for every subject, so those dots form a vertical line. Only `robust` shows a spread of k values.
- **R² is not directly comparable across methods.** Hursh-family models are scored on the log10 scale, while the improved and ZBEn models are scored on the natural scale.
- **Omax units:** in the current version of the script, some `Omax_…` columns report the **consumption value (Q)** at the Pmax point, while others report **expenditure (cost × Q)**. Check this before reporting Omax values, and use the `*_curves` sheets if you want expenditure computed explicitly.
- **Run time** grows with the number of subjects, mainly because of the `improved` and `zben` global searches.

## F. References

The script implements methods from these publications. Please cite the originals if you use the results in your work:

- **Hursh, S. R., & Silberberg, A. (2008).** Exponential demand equation of economic value.
- **Newman, M., & Ferrario, C. R. (2020).** Improved demand curve model.
- **Gilroy, S. P., et al. (2021).** Zero-bounded exponential model (ZBEn) with inverse hyperbolic sine (IHS) transformation.

*(Please look up the full titles and journals in the original papers before citing.)*
