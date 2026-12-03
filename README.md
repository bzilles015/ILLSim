<p align="center"><img src="assets/logo-512.png" width="128" alt="ILLSim logo"></p>

# ILLSim
### The Illest Monte Carlo Add-In for Excel

**Turn one guess into a range of outcomes. 10 distributions. Zero cost. All ILL.**

Mark the uncertain cells in your model, mark the results you care about, click Run. ILLSim recalculates your workbook thousands of times and tells you the odds: "80% chance it lands between X and Y, 35% chance we beat budget, and this assumption drives most of it." Built for FP&A (headcount, attrition, comp, vendor spend, revenue). Free, open source, its own ribbon tab, same look and feel as ILLXL.

**Status: v0.6 (all phases of SPEC.md).** Ten distributions, correlation between inputs, Latin Hypercube sampling, a progress window, result charts, a sensitivity (tornado) sheet, the Attrition Helper, a Settings window and an option to keep results in your model, built and tested (214 checks).

**Requires:** Excel for Windows (desktop). It is VBA with a custom ribbon, so it does not run in Excel for Mac or Excel on the web.

**Learn it:** [`docs\ILLSim_User_Guide.pdf`](docs/ILLSim_User_Guide.pdf) (every button), [`docs\ILLSim_FPA_Cookbook.pdf`](docs/ILLSim_FPA_Cookbook.pdf) (worked FP&A cases), and six ready-made [example workbooks](examples/README.md) that also explain what the add-in does and how to read the results.

## Use it
1. Install: close Excel and run `pwsh -File install.ps1` (or open `build\ILLSim.xlam`, or add it under File > Options > Add-ins).
2. In your model, select a typed-in number (or a block of them) and click **Add Input**. Pick a distribution, type its numbers, and watch the preview: a histogram plus mean / P10 / P50 / P90, with a plain-English note on when to use it. Several cells at once? Tick "Scale to each cell" and the numbers scale to each cell's value. Add Input on an existing input edits it.
3. Select a result cell, click **Add Output**. **Manager** lists every input and output: Go To, Edit, Turn On / Off, Remove. **Clear Setup** removes it all (your numbers are not changed).
   Inputs show purple and outputs green (conditional formats, so your own formatting stays; toggle with **Markers**).
4. Set **Iterations** on the ribbon (default 5,000), click **Run Simulation**. Esc stops a run.
5. Results open in a new workbook: Summary (mean, sd, P5 to P95), Charts (a histogram with P10/P50/P90 lines and an S-curve per output), Sensitivity (which inputs drive each output, with a tornado chart), Raw Data, Chart Data (the numbers behind the charts), Run Log.
6. Type a number in the **Target** column on Summary (a budget, say) to see the chance of landing at or below it and above it; the target line appears on both charts.

**Distributions:** Normal, Lognormal, Triangular, PERT, Uniform, Discrete, Bernoulli (yes/no), Binomial (how many of N), Poisson (event counts), Beta (a rate from 0 to 1).

**Correlations** (Setup): link two inputs so they move together (growth and churn, say). Pick the pair, type a rank correlation between -1 and +1 (0.3 weak, 0.6 strong, negative = opposite), Add. Each input keeps its own distribution; only the pairing changes (Gaussian copula). Impossible sets (A-B 0.9, B-C 0.9, A-C -0.9) are refused with an explanation.

**Latin Hypercube** (Run, tick box): spreads the draws evenly across each input's range, so results settle with far fewer iterations (500 iterations land within a few hundred of the true mean instead of a few thousand). Works with correlations.

**Progress window**: shows iterations, elapsed time and time left while a run is going; Stop or Esc ends it early and still reports. Runs estimated at over 5 minutes ask first.

**Attrition Helper** (Tools): select 1 cell for a year's leavers, or 12 cells for each month's, type the starting headcount and annual attrition %, and it sets up whole-number Binomial inputs (monthly rate = 1 - (1 - annual)^(1/12)).

Not sure which distribution? Click **Which Distribution?** for a plain-English cheat sheet (PERT is the safe default for a low / likely / high estimate).

Your inputs are always put back to their original values, even after Esc or an error. **Restore Inputs** repairs them if Excel crashed mid-run.
Keyboard: no shortcuts by design. Press Alt, then IS for the ILLSim tab, then the letters shown on each button.

## Build and test
```
pwsh -File build.ps1                 # build\ILLSim.xlam
pwsh -File tests\run-tests.ps1       # builds a dev copy and runs 214 checks in a hidden Excel
pwsh -File tests\ribbon-shot.ps1     # opens a visible Excel briefly, saves tests\screens\ribbon.png
pwsh -File tests\screenshots.ps1     # saves the Add Input, Attrition, Correlations, Progress and Manager windows and the charts to tests\screens\
pwsh -File tools\find-compile-error.ps1 -AddIn <file.xlam>   # reads a VBA compile error out of a hidden Excel
pwsh -File tools\make-icons.ps1      # regenerate the icons
```
Needs the Excel option "Trust access to the VBA project object model".

## Where things live
- `src\` VBA source (UTF-8): `modRandom` (Mersenne Twister), `modDist` (distributions), `modEngine` (run loop and results), `modSetup` (inputs and outputs stored on a very-hidden `_ILLSim` sheet in the model), `modSetupEdit` (list / edit / markers), `modPreview` (histogram picture), `modCharts` (results charts), `modSens` (rank correlation + tornado), `modCorr` (correlation pairs, Cholesky), `frmCorrelation.vba`, `frmProgress.vba`, `modAttrition` (Attrition Helper), `frmAttrition.vba`, `modGuide`, `modSettings`, `modUi`, `modRibbon`, `ribbon.xml`, `frmInput.vba` and `frmManager.vba` (windows built in code), `clsUiEvents.cls` (routes their events).
- `tests\vba\modSelfTest.bas` is imported only with `build.ps1 -Dev`.
- Settings: `%APPDATA%\ILLSim\settings.ini` (Iterations, Seed, SeedMode, ShowMarkers, Sampling, ResultsTarget). `frmSettings.vba` is the Settings window.

Regenerate the examples and PDFs: `pwsh -File tools\build-examples.ps1`, then `python tools\build_user_guide.py` and `python tools\build_cookbook.py` (the PDFs use Edge headless).

## Before public release
The name "ILLSim" is provisional (alternatives: ILLCarlo, ILLOdds, ILLRisk, ILLRoll). Decide before publishing. License: MIT.
